# NVIDIA（NVDA）收支與估值模型 v0.2.1（AI 半導體 Project：運算層第一個樣板）
# 用法：python3 nvidia/build_nvidia.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度 FY(t)＝t−1 年 2 月～t 年 1 月，約等於日曆年 t−1（FY(t) 直接取 CY(t−1)，不跨年加權；11/12 落在同一日曆年）。金額：十億美元（US$B）。
import sys, os, glob, re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "markets", "memory"))
sys.path.insert(0, os.path.join(ROOT, "tools"))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import market as MEM
sys.path.insert(0, os.path.join(ROOT, "siliconomics"))
import reader as SIL   # Siliconomics 快照（行業變數單一來源）
import cycle_position as CP
import valuation_rule as VR
import accel_share as AS
import tp_v2 as TP
import fcff_dcf as FD   # v0.3：標準版 DCF（無槓桿自由現金流＋WACC）共用模組

# v0.3.5／v0.3.6（2026-11-11）：NVIDIA v0.3.4 驗收採用規劃書（原則第 10 節 1–51 條；本資料夾 v035_post.py）。
# NV_STAGE＝0.3.5（展示與治理，數值不變）或 0.3.6（預設；數值改變）。NV_V36_PARTS：v0.3.6 數值項子集（逐項拆解用；預設全部 sh,tt,ratio,mw）。
# NV_OVERRIDE：敏感度快照用輸入覆寫（nvidia/sens_nvidia.py；「鍵=值;…」，值 @lo／@hi＝In 頁敏感度低／高欄；_P:參數=式＝引擎參數；_krdecay、_hbmflat、_cdxflat），正式建置不設。
STAGE = os.environ.get("NV_STAGE", "0.3.6"); V36 = STAGE >= "0.3.6"
V36P = set(os.environ.get("NV_V36_PARTS", "sh,tt,ratio,mw").split(",")) - {""} if V36 else set()
OVR = dict(x.split("=", 1) for x in os.environ.get("NV_OVERRIDE", "").split(";") if x)
MW = "mw" in V36P   # 原則 49：FY(t)＝11/12 × CY(t−1)＋1/12 × CY(t)
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
KEY = PatternFill("solid", fgColor="FFF2CC")
wb = openpyxl.Workbook()
def hdr(ws, row, labels):
    for j, h in enumerate(labels, 1):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
SC = ("A", "B", "C")
NVP = ("bw", "rb", "ru", "hp")                       # NVIDIA 四個世代
PNAME = {k: nm for k, nm, *_ in MEM.UNITS}
PLAT = [k for k, *_ in MEM.UNITS]

# ---------------- 讀入其他模型的成品（唯讀；不修改它們） ----------------
def only(pattern):
    fs = glob.glob(os.path.join(ROOT, pattern))
    assert len(fs) == 1, (pattern, fs)
    return fs[0]
TSMC_F = only("tsmc/dist/*.xlsx"); SKH_F = only("skhynix/dist/*.xlsx"); NET_F = only("markets/network/dist/*.xlsx")
BRG_F = only("markets/chip_bridge/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)

ws_ = openpyxl.load_workbook(TSMC_F, data_only=True)["In"]
TS = {}   # 台積電模型 In 頁：2029 顆數成長與情境顆數係數
for r in ws_.iter_rows(min_row=4):
    k = r[0].value
    if k and (k.startswith("um2") or k.startswith("g29_") or k.startswith("u_")):
        TS[k] = (r[4].value, f"{rel(TSMC_F)}｜In!E{r[0].row}")
for k, nm, u_, gb, tag, src in MEM.UNITS:     # 與 markets/memory 的 UNITS 必須一致（同一份）
    for i, y in enumerate((26, 27, 28)):
        assert abs(TS[f"u_{k}_{y}"][0] - u_[i]) < 1e-9, (k, y)
for s_ in SC:                                  # 情境係數與 markets/memory 的 SCEN_UNITS 一致
    assert abs(TS[f"um28_{s_}"][0] - MEM.SCEN_UNITS[s_][0]) < 1e-9 and abs(TS[f"um29_{s_}"][0] - MEM.SCEN_UNITS[s_][1]) < 1e-9

wsn = openpyxl.load_workbook(NET_F, data_only=True)
NETU = {}   # 網通模型 Units 頁 2029 顆數：須等於 UNITS 28 年 ×(1+g29)（同一份成長率）
for r in wsn["Units"].iter_rows(min_row=4, max_row=11):
    NETU[r[0].value] = r[4].value
for k, nm, u_, *_ in MEM.UNITS:
    assert abs(NETU[nm] - u_[2] * (1 + TS[f"g29_{k}"][0])) < 1e-9, nm
NETM = None; REP = None
for r in wsn["Mkt"].iter_rows(min_row=4):
    if r[0].value == "NVIDIA 網通（本模型歸屬）":
        NETM = ([r[2 + j].value for j in range(4)], f"{rel(NET_F)}｜Mkt!C{r[0].row}:F{r[0].row}")
for r in wsn["In"].iter_rows(min_row=4):
    if r[0].value == "rep_nv26":
        REP = ((r[3].value, r[4].value, r[5].value), f"{rel(NET_F)}｜In!D{r[0].row}:F{r[0].row}")
assert NETM and REP and all(v is not None for v in NETM[0])
for r in wsn["In"].iter_rows(min_row=4):     # 網通模型的 2029 成長率須等於台積電模型的
    if r[0].value and r[0].value.startswith("g29_"):
        assert abs(r[4].value - TS[r[0].value][0]) < 1e-9, r[0].value

wsb = openpyxl.load_workbook(BRG_F, data_only=True)["Rack"]
BR = {}   # 橋接表 Rack 頁：欄 B＝GB300、C＝VR200（2026 HBM 價）
for r in wsb.iter_rows(min_row=4, max_row=32):
    lab = str(r[0].value or "")
    for key, pre in (("hbm_px", "HBM 單價"), ("module", "GPU 模組售價"), ("cpu", "CPU（"), ("lpddr", "非 HBM DRAM"), ("resid", "殘差：匣級"),
                     ("rack", "機架售價"), ("gm_chip", "  NVIDIA 晶片層級毛利率")):
        if lab.startswith(pre) and key not in BR:
            BR[key] = (r[1].value, r[2].value, r[3].value, r[4].value, r[0].row)
assert len(BR) == 7, BR
wsb_in = openpyxl.load_workbook(BRG_F, data_only=True)["In"]
GPUP = [c.value for c in wsb_in[15][3:9]]   # In!D15:I15：GB300 低／基準／高、VR200 低／基準／高
assert abs(GPUP[1] - BR["module"][0]) < 1e-9 and abs(GPUP[4] - BR["module"][1]) < 1e-9, GPUP
BRG_REF = lambda key, col: f"{rel(BRG_F)}｜Rack!{col}{BR[key][4]}"

wsk = openpyxl.load_workbook(SKH_F, data_only=True)
HBMP = {}; CDX = {}
for r in wsk["Mkt"].iter_rows(min_row=4):
    lab = str(r[0].value or "")
    if lab.startswith("HBM 單價（"):
        HBMP[lab[-2]] = ([r[2 + j].value for j in range(5)], f"{rel(SKH_F)}｜Mkt!C{r[0].row}:G{r[0].row}")
for r in wsk["Path"].iter_rows(min_row=10, max_row=20):
    if r[0].value == "一般 DRAM" and r[1].value in SC and isinstance(r[2].value, (int, float)) and r[2].value > 1.1 and r[3].value > 4:
        CDX[r[1].value] = ([r[2 + j].value for j in range(5)], f"{rel(SKH_F)}｜Path!C{r[0].row}:G{r[0].row}")
assert sorted(HBMP) == list(SC) and sorted(CDX) == list(SC), (HBMP.keys(), CDX.keys())

PEAK, PEAK_SRC = CP.peak_years(ROOT)   # 見頂年度（日曆年）：設備市場模型
assert tuple(CP.classify_lag(2028, PEAK[s_]) for s_ in ("A", "B", "C")) == ("中段", "中段", "見頂"), PEAK   # 擁有者 2026-10-23 核准的結果：FY2028 在 A、B 為中段、C 為見頂

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億美元（US$B）；每顆價格：千美元（US$K）；顆數：百萬顆。每個輸入附兩個來源（找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間。SemiAnalysis 未單獨使用。公司原文＝NVIDIA 8-K 新聞稿（nvidianews.nvidia.com）；CFO 書面說明與 10-Q 在建置環境無法開啟，標「未找到」"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
PR = "https://nvidianews.nvidia.com/news/nvidia-announces-financial-results-for-"
N1 = "NVIDIA 8-K 新聞稿 "

sec("A. 加速器顆數（markets/memory 與 HBM、台積電、網通模型同一份；情境係數讀台積電模型成品，不另訂）")
for k, nm, u_, gb, tag, src in MEM.UNITS:
    for i, y in enumerate((26, 27, 28)):
        inp(f"u_{k}_{y}", f"{nm} 顆數 20{y}", "百萬顆", None, u_[i], None, tag, "markets/memory/market.py UNITS：" + src if i == 0 else "同上", f"台積電模型 {TS[f'u_{k}_{y}'][1]}（值相同，建置時檢查）" if i == 0 else "同上")
    inp(f"g29_{k}", f"{nm} 2029 顆數成長", "%", None, TS[f"g29_{k}"][0], None, "Assumed", TS[f"g29_{k}"][1], "markets/memory 無 2029；沿用台積電模型（網通模型相同，建置時檢查）")
for s in SC:
    inp(f"um28_{s}", f"情境 {s}（個股自訂）：2028 顆數 ÷ 原始顆數", "x", None, TS[f"um28_{s}"][0], None, "Assumed", TS[f"um28_{s}"][1], SIL.scen_note(s, 28, TS[f"um28_{s}"][0]))
    inp(f"um29_{s}", f"情境 {s}（個股自訂）：2029 顆數 ÷ 原始顆數", "x", None, TS[f"um29_{s}"][0], None, "Assumed", TS[f"um29_{s}"][1], SIL.scen_note(s, 29, TS[f"um29_{s}"][0]))
for k in NVP:
    gb = [g for kk, nm, u_, g, t, sr in MEM.UNITS if kk == k][0]
    for i, y in enumerate((26, 27, 28)):
        inp(f"gb_{k}_{y}", f"{PNAME[k]} 每顆 HBM 20{y}", "GB", None, gb[i], None, "Interested-party", "markets/memory/market.py UNITS（GB300：B300 288；Rubin 288；Rubin Ultra：NVIDIA 1 TB／封裝）", "2029 沿用 2028" if i == 0 else "同上")

sec("B. 每顆售價（運算部分）：GPU 模組＋CPU＋LPDDR＋匣級加價中 NVIDIA 保留的部分（US$K／顆；橋接表 v0.2.1 Rack 頁）")
# v0.3.12（2026-11-18；Siliconomics v0.21 決策 S57；chat 端裁示：條件 (1)「每 GW 金額」含 NVIDIA 個股每顆售價）：
# Blackwell、Rubin 的 GPU 模組售價改由「每封裝 NVIDIA 資料中心營收」（Siliconomics In 頁 M28b ppr_bw／ppr_rb，NVIDIA 認列口徑，含 NVIDIA 自賣網通）倒推：
#   模組價＝每封裝營收 − CPU − LPDDR − k_tray × 匣級加價 − 每封裝網通營收（本模型網通另列，避免重複計入）。
# 每封裝網通營收＝本模型網通歸屬 ÷ 同年市場層 NVIDIA 顆數（Blackwell 用 2026、Rubin 用 2027，與 ppr 證據年份對應）。原橋接表模組價（40.4／55）留在說明欄
_pb, _pr = SIL.row9("ppr_bw"), SIL.row9("ppr_rb")
inp("ppr_bw", "每封裝 NVIDIA 資料中心營收：Blackwell（NVIDIA 認列口徑，含網通）", "US$K", _pb[3], _pb[4], _pb[5], "Derived",
    f"Siliconomics {SIL.VERSION} SIF_ppr_bw（In 頁 M28b；docs/reports/20261118_三層對帳/rubin-price/20261118_Rubin單價與顆數更新.md 結論 2：四條證據線 B1–B4）", "同步來源：Siliconomics 快照（建置時讀取，不另抄）；B1–B3 部分源自 NVIDIA 自己的說法，只有 B4（IREN）獨立")
inp("ppr_rb", "每封裝 NVIDIA 資料中心營收：Rubin（VR200；NVIDIA 認列口徑，含網通）", "US$K", _pr[3], _pr[4], _pr[5], "Derived",
    f"Siliconomics {SIL.VERSION} SIF_ppr_rb（In 頁 M28b；rubin-price 報告結論 1：R1、R2、R3 重疊）", "同步來源：Siliconomics 快照；最弱輸入：Nscale Monarch 460 MW 口徑未驗證、Nebius 為反證、R1 與 R2 共用 NVIDIA 每 GW 400 億說法")
inp("netpp_bw", "每封裝網通營收（Blackwell 用；2026＝net_26 ÷ 市場層 NVIDIA 顆數 2026）", "US$K", None, "=net_26/(u_bw_26+u_rb_26+u_ru_26+u_hp_26)", None, "Derived", "本頁 D 節 net_26 與 A 節 u_*_26", "倒推模組價時扣除，因為本模型的網通營收另列（PL 網通列）")
inp("netpp_rb", "每封裝網通營收（Rubin 用；2027＝net_27 ÷ 市場層 NVIDIA 顆數 2027）", "US$K", None, "=net_27/(u_bw_27+u_rb_27+u_ru_27+u_hp_27)", None, "Derived", "本頁 D 節 net_27 與 A 節 u_*_27", "同上")
_PM = lambda k, sfx: f"=ppr_{k}{sfx}-pcpu_{k}-plp_{k}-k_tray*pres_{k}-netpp_{k}"
inp("pm_bw", "GPU 模組售價：Blackwell（GB300，NVIDIA 對買方；由每封裝營收倒推）", "US$K", _PM("bw", "_lo"), _PM("bw", ""), _PM("bw", "_hi"), "Derived",
    "＝ppr_bw − pcpu_bw − plp_bw − k_tray × pres_bw − netpp_bw（v0.3.12 起；Siliconomics v0.21 決策 S57）", f"v0.3.11 以前＝{BRG_REF('module', 'B')} 橋接表 In!D15:F15 {GPUP[0]}／{BR['module'][0]}／{GPUP[2]}（機架內口徑）")
inp("pm_rb", "GPU 模組售價：Rubin（VR200；由每封裝營收倒推）", "US$K", _PM("rb", "_lo"), _PM("rb", ""), _PM("rb", "_hi"), "Derived",
    "＝ppr_rb − pcpu_rb − plp_rb − k_tray × pres_rb − netpp_rb（v0.3.12 起；2026 與 2027 同值）", f"v0.3.11 以前＝{BRG_REF('module', 'C')} 橋接表 In!G15:I15 {GPUP[3]}／{BR['module'][1]}／{GPUP[5]}；Bernstein、Fubon 二手估計見 Recon")
inp("pm_ru", "GPU 模組售價：Rubin Ultra（對 Rubin 結構比）", "US$K", "=pm_rb*60/55", "=pm_rb*75/55", "=pm_rb*100/55", "Assumed",
    "無：未發布。維持 v0.3.11 對 Rubin 的結構比（低／基準／高＝60／75／100 對 55）× pm_rb", "v0.3.11 以前 60／75／100（BofA 估 Rubin Ultra 機架約 $21M，二手）")
inp("pm_hp", "GPU 模組售價：Hopper（H200 等）", "US$K", 25, 30, 35, "Assumed", "無：2026 出貨僅 0.5M，影響小", "第二來源：未找到")
for k, col, nm in (("bw", "B", "GB300"), ("rb", "C", "VR200")):
    inp(f"pcpu_{k}", f"CPU 每顆 GPU 分攤（{nm}）", "US$K", None, round(BR["cpu"][0 if col == "B" else 1] * 1000 / 72, 6), None, "Derived", BRG_REF("cpu", col) + "（$M／架 × 1000 ÷ 72）", "NVIDIA 自家 Grace／Vera")
    inp(f"plp_{k}", f"LPDDR5X 每顆 GPU 分攤（{nm}）", "US$K", None, round(BR["lpddr"][0 if col == "B" else 1] * 1000 / 72, 6), None, "Derived", BRG_REF("lpddr", col) + "（÷ 72）", "隨一般 DRAM 價格路徑變動（見 D 節）")
    inp(f"pres_{k}", f"匣級加價（殘差）每顆 GPU（{nm}）", "US$K", None, round(BR["resid"][0 if col == "B" else 1] * 1000 / 72, 6), None, "Derived", BRG_REF("resid", col) + "（÷ 72）", "匣級電路板、供電與 NVIDIA／ODM 匣級加價；NVIDIA 保留比例見 k_tray")
inp("pcpu_ru", "CPU 每顆 GPU 分攤（Rubin Ultra）", "US$K", None, "=pcpu_rb", None, "Analogy", "比照 VR200", "—")
inp("plp_ru", "LPDDR5X 每顆 GPU 分攤（Rubin Ultra）", "US$K", None, "=plp_rb", None, "Analogy", "比照 VR200", "—")
inp("pres_ru", "匣級加價每顆 GPU（Rubin Ultra）", "US$K", None, "=pres_rb", None, "Analogy", "比照 VR200", "—")
inp("pcpu_hp", "CPU 每顆 GPU 分攤（Hopper）", "US$K", None, 0, None, "Assumed", "Hopper 以 HGX 板出貨，價格已含在模組價", "—")
inp("plp_hp", "LPDDR5X 每顆 GPU 分攤（Hopper）", "US$K", None, 0, None, "Assumed", "同上", "—")
inp("pres_hp", "匣級加價每顆 GPU（Hopper）", "US$K", None, 0, None, "Assumed", "同上", "—")
inp("k_tray", "匣級加價中 NVIDIA 保留的比例", "x", 0.0, 0.5, 1.0, "Assumed", "無：橋接表殘差由 NVIDIA 與 ODM 共享，公司未揭露", "第二來源：未找到。影響運算營收水準（Blackwell 每顆 ±1.5K）；FY2027 的水準差額見 Recon")
inp("hpx_bw", "HBM 單價 2026 合約：Blackwell（GB300）", "US$/GB", None, BR["hbm_px"][0], None, "Derived", BRG_REF("hbm_px", "B"), "橋接表 In!hbm_p（Tokenomics）；Hopper 比照")
inp("hpx_rb", "HBM 單價 2026 合約：Rubin（VR200）", "US$/GB", None, BR["hbm_px"][1], None, "Derived", BRG_REF("hbm_px", "C"), "Rubin Ultra 比照；HBM4 估計 $15–53/GB（Silicon Analysts／Fubon／Bernstein，二手，見 Recon）")
inp("hpx_ru", "HBM 單價 2026 合約：Rubin Ultra", "US$/GB", None, "=hpx_rb", None, "Analogy", "比照 VR200", "—")
inp("hpx_hp", "HBM 單價 2026 合約：Hopper", "US$/GB", None, "=hpx_bw", None, "Analogy", "比照 GB300", "—")
inp("abs_mem", "HBM／LPDDR 漲價由 NVIDIA 吸收的比例（其餘轉嫁到售價）", "x", 0.0, 0.5, 1.0, "Assumed", "無：橋接表 Rack 頁列兩端（D 欄吸收＝1、E 欄全額轉嫁＝0）；公司稱 FY2028 Q1 起調價（二手：Yahoo Finance、247wallst）", "第二來源：未找到。擁有者待定基準值；基準取兩端中點，不為對上公司毛利率指引而調（指引只在 Recon 對帳）")

sec("C. 記憶體價格路徑（讀 skhynix 成品；唯讀；情境別）")
for s in SC:
    for j, y in enumerate((26, 27, 28, 29)):
        inp(f"hbm_{s}_{y}", f"HBM 混合單價 20{y}（{s}）", "US$/GB", None, HBMP[s][0][j + 1], None, "Derived", HBMP[s][1], "markets/memory：2026 BofA $14.6/GB；2027 +100% 三情境相同；2028–29 依情境" if (s == "A" and y == 26) else "同上")
for s in SC:
    for j, y in enumerate((26, 27, 28, 29)):
        inp(f"cdx_{s}_{y}", f"一般 DRAM 合約價年均指數 20{y}（{s}；2025Q1＝1）", "x", None, CDX[s][0][j + 1], None, "Derived", CDX[s][1], "LPDDR 成本隨一般 DRAM 合約價（Analogy）" if (s == "A" and y == 26) else "同上")

sec("D. 網通（讀 markets/network 成品；情境 A（原始顆數），B／C 依 NVIDIA 顆數係數縮放——網通金額與顆數成正比、組合不變，故縮放精確）")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"net_{y}", f"NVIDIA 網通（本模型歸屬）20{y}", "US$B", None, NETM[0][j], None, "Derived", NETM[1], "廠商歸屬比例為 Assumed（markets/network In 頁 E 節）；2026 較實際推估低 16.6%（見 Recon）" if y == 26 else "同上")
inp("rep_nv26", "NVIDIA 網通營收 2026（實際＋推估）", "US$B", REP[0][0], REP[0][1], REP[0][2], "Verified／Derived", REP[1], "Q1 FY27 14.8（公司，8-K 新聞稿）、Q2 約 17.5（法說「季增 18%」，二手）、Q3–Q4 Assumed")
inp("net_q1", "Data Center 網通營收 Q1 FY27", "US$B", None, 14.8, None, "Verified", PR + "first-quarter-fiscal-2027（公司最後一次揭露 compute／networking 拆分）", "Q2 FY27 起不再揭露：未找到（CFO 書面說明無法開啟）")
inp("c_net", "網通非 HBM 成本占營收", "x", 0.2, 0.3, 0.4, "Assumed", "無：公司不揭露網通毛利率", "第二來源：未找到。決定網通毛利率 60–80%")

sec("E. Edge Computing（PC、遊戲機、工作站、機器人、車用；自 Q1 FY27 起公司只揭露 Data Center 與 Edge Computing 兩個平台）")
inp("gm_edge", "Edge Computing 毛利率", "x", 0.5, 0.6, 0.7, "Assumed", "無：公司不揭露平台毛利率（舊 Gaming／ProViz／Auto 的毛利率亦未揭露）", "第二來源：未找到")
inp("eg", "Edge Computing 營收年增（FY2028 起）", "%", 0.0, 0.08, 0.15, "Assumed", "公司：Q2 FY27 年增 27%、季增 13%；記憶體成本壓抑消費端需求（二手）", "第二來源：未找到")
inp("edge_q", "Edge Computing 季增（Q4 FY27 假設）", "%", 0.0, 0.05, 0.10, "Assumed", "Q1 FY27 季增 10%、Q2 季增 13%、Q3 季增 14%（公司）", "外部稽核優化 W3-4（2026-11-23）：Q3 改實績後只用於 Q4；值不變")

sec("F. 中國資料中心運算（基準為 0＝公司 Q4 FY27 指引假設；只在 Sens 列「恢復」）")
inp("cn_amt", "中國恢復後的資料中心運算營收（FY2028 起，每年）", "US$B", 10, 20, 40, "Assumed", "公司 Q4 FY27 指引（2026-11-17 新聞稿）同樣不假設中國資料中心運算營收（Q3 對中國出貨 Hopper 產品 $2.4B，CFO Commentary）；原文：公司 Q3 FY27 指引不假設中國資料中心運算營收；Q2 FY27 的 H200 對中國出貨 < 資料中心營收的 1%（二手：Yahoo／CNBC 摘要）", "第二來源：未找到。FY2026 Q1 H20 費用 $4.5B（公司）作為量級參照")

sec("G. 營業費用、稅、股數（FY2028 起）")
inp("phi", "營業費用成長對營收成長的彈性", "x", 0.4, 0.6, 0.8, "Derived", "FY2027 錨點營業費用年增 ÷ 營收年增（Q 頁：約 0.6）", "低／高 Assumed")
inp("g_opx_min", "營業費用年增下限", "%", 0.0, 0.05, 0.10, "Assumed", "無", "營收下滑時費用僵固")
inp("opx_adj", "營業費用額外占營收比（Sens 用；基準為 0）", "pt", -0.02, 0.0, 0.02, "Assumed", "無", "Sens 用 ±2 個百分點")
inp("tx_f", "有效稅率（FY2028 起）", "%", 0.16, 0.17, 0.18, "Interested-party", "公司：FY2027 全年 GAAP／non-GAAP 稅率 16.0%–18.0%（Q2 FY27 新聞稿）", "FY2026 15.1%、Q1 FY27 16.6%、Q2 16.5%（公司，Q 頁）")
inp("oth_f", "其他收益淨額（不含權益證券損益；FY2028 起每年）", "US$B", 0.5, 1.2, 2.4, "Assumed", "FY2026 2.1、Q1 FY27 0.43、Q2 FY27 0.00（GAAP 扣權益證券損益；Q 頁）", "權益證券損益屬一次性，一律排除")
inp("sh_g", "稀釋股數年變動（FY2028 起）", "%", -0.025, -0.012, 0.0, "Derived", "FY2025→FY2026 −1.2%（公司，Q 頁）；Q2 FY27 回購 $19.7B＋股息 $6.0B、剩餘授權約 $99B（公司）", "低／高 Assumed")

# 外部稽核優化 W3-4（2026-11-23）：第三季（FY2027 Q3）財報滾入。Q3 改實績（Q 頁 I 欄）；Q4 照原本處理 Q3 的做法改用公司已公布的季度指引中點
# （規則 X3 的 AI半導體 例外：已公布季度指引作當年錨點，標 Interested-party）。原 q3_rev、q3_gm、q3_opx（Q3 指引）與 q4_g、q4_opx_g（Q4 假設）刪除。
# 公司沒給指引的項目（其他收益、股數）沿用原假設；稅率沿用全年指引。Q4 含多一週（公司原文 includes an additional week），指引已含，模型不另調。
sec("H. FY2027 錨點假設（Q1～Q3 實績＋Q4 指引）")
inp("q4_rev", "Q4 FY27 營收指引（±3%）", "US$B", 126.1, 130.0, 133.9, "Interested-party", PR + "third-quarter-fiscal-2027：Revenue is expected to be $130.0 billion, plus or minus 3%；不假設中國資料中心運算營收；該季多一週", "CFO Commentary（s201.q4cdn.com/141608511/files/doc_financials/2027/Q327/Q3FY27-CFO-Commentary.pdf）同值；Hist 頁 h_q4g_rev 同值")
inp("q4_gm", "Q4 FY27 毛利率指引（GAAP＝non-GAAP）", "%", 0.71, 0.715, 0.72, "Interested-party", PR + "third-quarter-fiscal-2027：GAAP and non-GAAP gross margins between 71.0% and 72.0%", "基準取區間中點；原為 Assumed 0.71／0.715／0.74（二手報導），基準值相同")
inp("q4_opx", "Q4 FY27 GAAP 營業費用指引", "US$B", None, 11.0, None, "Interested-party", PR + "third-quarter-fiscal-2027：GAAP 約 $11.0B（non-GAAP $10.7B）", "—")
inp("q_oth", "Q4 FY27 其他收益淨額（不含權益證券損益）", "US$B", 0.0, 0.35, 0.45, "Assumed", "Q1 FY27 0.43、Q2 0.00、Q3 −0.27（GAAP 扣權益證券損益）；non-GAAP 0.46、0.30、0.25（公司）", "公司 Q4 指引未列其他收益：未找到；沿用原假設值")
inp("tx_27", "Q4 FY27 有效稅率", "%", 0.16, 0.17, 0.18, "Interested-party", "公司：FY2027 全年 16.0%–18.0%（Q3 FY27 新聞稿維持）", "Q3 實績 17.4%（Q 頁）")
inp("q_sh", "Q4 FY27 稀釋股數季變動", "%", -0.006, -0.003, 0.0, "Derived", "FY2026 季均 −0.2%（公司，Q 頁）；FY27 Q1→Q2 −0.4%、Q2→Q3 −0.4%", "—")

sec("I. 公司指引與共識（只作 Recon 對帳，不作校準）")
inp("g28_gr", "公司 FY2028 營收年增", "%", None, 0.70, None, "Interested-party", "Q2 FY27 法說（二手：Yahoo Finance、CNBC 標題確認「約 70%」）；假設供給受限；逐字稿未取得", "工作單記約 US$690B：未找到公司直接陳述的美元金額，Recon 以 FY2027 錨點 ×1.7 推算")
inp("g28_gm", "公司 FY2028 毛利率指引", "%", 0.72, 0.725, 0.73, "Interested-party", "二手報導：FY2028 全年 72–73%（Q1 FY28 起調價生效）；Q4 FY27 谷底 71–72%（moomoo、biggo；逐字稿未取得）", "公司 Q3 FY27 指引 74.0%（8-K）")
inp("cons_g28", "共識 FY2028 營收年增（指引後）", "%", None, 0.63, None, "Interested-party", "Yahoo Finance 摘要（二手）；指引前 LSEG 約 44%", "第二來源：未找到")
inp("cons_rev27", "共識 FY2027 營收", "US$B", None, 411.7, None, "Interested-party", "stockanalysis.com（搜尋摘要，頁面無法開啟）；另一來源 396（可能較舊）", "—")
inp("cons_eps27", "共識 FY2027 EPS", "US$", None, 9.31, None, "Interested-party", "stockanalysis.com（搜尋摘要）；9.28–9.31 的其他摘要", "新口徑 non-GAAP（含 SBC）")
inp("cons_eps28", "共識 FY2028 EPS", "US$", 15.70, 15.91, 16.13, "Interested-party", "247wallst 2026-10-19：15.70–15.91；Wallstreetzen 平均 16.13（68 位分析師，區間 13.13–19.65）", "新口徑 non-GAAP（含 SBC）。FY2029 共識：未找到")
inp("th_mult", "命題中現價對「2027 年 EPS」的倍數（日曆年 2027＝FY2028）", "x", None, 13.5, None, "Interested-party", "擁有者命題（工作單）", "對照：現價 ÷ 共識 FY2028 EPS 約 13.4–13.5x（Val 頁）")
inp("th_sh_lo", "命題：2027 年 NVIDIA 金額份額（下緣）", "%", None, 0.75, None, "Interested-party", "擁有者命題；可歸屬的外部來源：未找到（Kaiso：2028 前 60–75%；Silicon Analysts：2025 約 80%）", "—")
inp("th_sh_hi", "命題：2027 年 NVIDIA 金額份額（上緣）", "%", None, 0.80, None, "Interested-party", "同上", "—")

sec("J. 各家每顆加速器金額（份額計算用；模組層級，與 NVIDIA 的 GPU 模組價同一口徑）")
for _k in ("pa_amd", "pa_tpu", "pa_trn", "pa_oth"):   # 加速器每顆售價：Siliconomics In 頁 M6（v0.3 起）
    inp(*SIL.row9(_k))
inp("dsh", "ASIC 金額份額變動（Sens 用；NVIDIA 份額 ±）", "pt", None, 0.05, None, "Assumed", "無", "Sens 用 ±5 個百分點")
inp("uk", "NVIDIA 顆數係數（Sens 用；FY2028 起乘以所有 NVIDIA 世代顆數）", "x", 0.9, 1.0, 1.1, "Assumed", "無", "±10%")

sec("K. 價格與估值")
inp("px", "股價（2026-11-20 收盤）", "US$", None, 125.53, None, "Verified", "工作單 px1120；Yahoo Finance 日線收盤 2026-11-20（markets/invest_map/data/closes_20261109_20261120.csv）", "v0.3.13 為 2026-11-13 收盤 162.85；v0.3.10 為 2026-11-05 收盤 181.6；v0.3.3 為 2026-11-04 收盤 200.13；v0.3.2 為 2026-10-23 收盤 210.96（markets/invest_map/data/prices.csv）；v0.1.2 為 10-22 收盤 212.21。股數量級核對（v0.1.2）：市值約 $5.12T ÷ 212.21 ≈ 24.1B 股，與 Q2 FY27 稀釋股數 24.285B 同量級")
inp("r_disc", "折現率（把 FY2028 年底隱含價折回現在；參考用）", "%", 0.08, 0.10, 0.12, "Assumed", "無", "FY2028 年底（2028-01）距 2026-10-22 約 1.27 年")
for s in SC:
    inp(f"pk_{s}", f"情境 {s}：設備市場見頂年度（日曆年；循環位置規則用）", "年", None, PEAK[s], None, "Derived", PEAK_SRC[s], "共用規則（tools/cycle_position.py）：NVIDIA 的 FY(t) 對照日曆年 t−1，用 classify_lag；設備市場模型的情境係數為 Assumed" if s == "A" else "同上")
sec("L. 目標價情境權重（v0.1.2 新增；Val 頁第 0 節用）")
for s, w in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s}", f"目標價情境權重 {s}", "%", None, w, None, "Assumed", "Andy 可改（工作單 2026-10-25 預設 A 0.3／B 0.5／C 0.2）", "三者合計應為 100%（Val 頁第 0 節列示）")
sec("M. 目標價參數（v0.2 新增：DCF 與 Comparable 加權、FY2030 後收斂法；v0.3 起 DCF 改為標準版，折現率見 M2 節；黃底＝Andy 可改）")
inp("tp_g", "PL 延伸期營收年增的收斂目標（情境 B；FY2032；v0.3 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單 2026-10-25）", "v0.3 刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）；本值只決定 FY2031–FY2032 營收收斂路徑")
inp("tp_gd", "延伸期 A／C 情境長期成長相對 tp_g 的差（A＋、C−）", "pt", None, 0.02, None, "Assumed", "工作單 2026-10-25：A＝tp_g＋2pt、C＝tp_g−2pt", "—")
inp("tp_w_dcf", "目標價中 DCF 的權重（其餘為 Comparable）", "%", None, 0.5, None, "Assumed", "Andy 可改（Andy 2026-10-25 11:53 定 50／50）", "Sens 頁 0.3／0.7")
inp("nm10", "十年平均淨利率（FY2016–FY2025，GAAP）：延伸期 C 情境的收斂目標", "%", None, 0.3118, None, "Derived",
    "finboard.net NVDA 損益表（營收、淨利，US$M）：FY2016 5,010／614、FY2017 6,910／1,666、FY2018 9,714／3,047、FY2019 11,716／4,141、FY2020 10,918／2,796、FY2021 16,675／4,332、FY2022 26,914／9,752、FY2023 26,974／4,368、FY2024 60,922／29,760、FY2025 130,497／72,880；十年淨利率平均 31.18%",
    "valueinvesting.io 淨利率 FY2017–FY2025 逐年相同（24.11%…55.85%）；本模型 EPS 口徑（GAAP 扣權益證券損益）與 GAAP 淨利相近")
inp("cons_tp", "市場共識目標價（賣方平均）", "US$", None, 328.95, None, "Interested-party", "stockanalysis.com（62 位分析師平均，2026-10-25 頁面；現價為 10-23 收盤）", "賣方有目標價誘因；只作對照，不進目標價")
# v0.3：標準版 DCF（無槓桿自由現金流＋WACC；tools/fcff_dcf.py）。評價日（折現基準日）沿用 v0.2 的 2026 年底；股價、rf 為 2026-10-23；資產負債為 10-Q 2026-07-26
Q2PR = PR + "second-quarter-fiscal-2027（資產負債表）"
Q10 = "NVIDIA 10-Q（季度結束 2026-07-26）https://www.sec.gov/Archives/edgar/data/0001045810/000104581026000075/nvda-20260726.htm（經 opencapital.sh 文字版讀取）"
for _row in FD.in_rows(dict(
        date="2026-12-31（同 v0.2 DCF 基準日）", amt="US$B", shu="十億股",
        rf=(0.0500, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取）",
            "FRED DGS10（同一序列，https://fred.stlouisfed.org/series/DGS10）：10-28～10-30 5.05%／4.98%／4.94% 與財政部表一致；rf 沿用 2026-10-23（v0.3.4 只把股價與同業報價換成 2026-11-05 收盤）", "無風險利率（美國 10 年期公債殖利率，2026-10-23）"),
        beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived",
                    "自算產業 β：US 半導體 同業 13 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 S&P 500 迴歸，Hamada 去槓桿、現金修正），以本公司市值 D/E 與稅率重新加槓桿（βL＝βU ×（1＋(1 − tax_w) × D/E））",
                    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。Sens 低／高（Analogy；v0.3.2 起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）"),
        kd=("=(3.5*0.0439+3.5*0.0445+4*0.046+3.5*0.0482+4*0.0501+3*0.0561+3.5*0.0566)/25", "Derived",
            Q10 + "：2026-06 發行七批票據共 250 億美元，有效利率 4.39%–5.66%（本格為本金加權平均）", "負債占資本 < 1%，對 WACC 影響可忽略"),
        tax_w=("=(4.058/33.818+11.146/84.026+Q!F19)/3", "Derived",
               "近三年有效稅率平均：FY2024 4,058 ÷ 33,818＝12.0%、FY2025 11,146 ÷ 84,026＝13.3%（" + PR + "fourth-quarter-and-fiscal-2025）、FY2026 Q!F19（15.1%）",
               "只用於債務稅盾；NOPAT 用 PL 頁各年有效稅率（FY2028 起 tx_f 17%），與淨利還原 EBIT 同一稅率"),
        debt=(33.5, "Verified", Q10 + "：票據本金合計 33,500（US$M；帳面 33,366＝短期 1,000＋長期 32,366）", Q2PR + "：短期債務 1,000、長期債務 32,366"),
        lease=(5.494, "Verified", Q10 + " 附註 14：營業租賃負債現值 5,494（流動 509＋非流動 4,985）", Q2PR + "：長期營業租賃負債 4,985"),
        cash=(56.586, "Verified", Q2PR + "：現金及約當現金 22,443＋有價債務證券 34,143（2026-07-26，US$M）", Q10 + "（同值）"),
        inv=(93.94, "Verified", Q2PR + "：有價權益證券 42,783＋非上市權益證券 51,157（2026-07-26，US$M）",
             Q10 + "（同值）。權益證券損益不進 EPS（Q 頁），故以帳面計入評價；非上市部分為帳面，Sens 測不計"),
        mi=(0.0, "Verified", Q10 + "：無少數股權", "—"),
        stub=dict(bs_date="2026-07-26", val_date="2026-12-31", bs_src=Q2PR + "；" + Q10,
                  div=("=0.25*sh_v", "Derived", Q2PR.replace("（資產負債表）", "") + "：已宣告季度股息每股 0.25 美元，2026-10-01 發放（落在 2026-07-26～2026-12-31）；× 評價用股數 sh_v",
                       "外部稽核優化 W3-4（2026-11-23）：Q3 FY27 新聞稿已宣告下一次股息每股 0.25 美元（2026-12-23 發放、登記日 12-02），同樣落在 stub 期，兩次都扣（In 頁 stub_div）；買回無已宣告金額，不扣（股數沿用 Q2 稀釋股數，與 FCFF 一致）")),
        dps=("=0.25*4", "Derived", Q2PR.replace("（資產負債表）", "") + "：下一次季度股息每股 0.25 美元（2026-10-01 發放）；評價日 2026-12-31 到目標時點 2027-12-31 之間假設四次、金額不變",
             "The Motley Fool 2026-05-21「Nvidia just raised its dividend by 2,400%」（每季 0.01 → 0.25 美元）；https://www.fool.com/investing/2026/05/21/nvidia-just-raised-its-dividend-by-2400-and-that-w/"),
        sh=("=Q!H21", "Verified", "Q2 FY27 稀釋加權股數 24.285 十億股（Q 頁 H21；公司 8-K）", "回購由 FCFF 支應，評價用最近一季稀釋股數，不另推未來股數"),
        fc_da=(None, "=da_rev", None, "Verified", "＝In 頁 da_rev（FY2026 10-K：2,843 ÷ 215,938）", "H1 FY27 2,124 ÷ 營收 177.8B＝1.19%（公司 8-K）"),
        fc_cx=(None, "=cx_rev", None, "Verified", "＝In 頁 cx_rev（FY2026 10-K：6,042 ÷ 215,938）", "H1 FY27 4,434 ÷ 177.8B＝2.49%（公司 8-K）；Sens 用 fc_cx_d ±1pt"),
        fc_wc=(0.10, "=((9.999+5.282+3.08-2.699-6.682)/60.922+(23.065+10.08+3.771-6.31-11.737)/130.497+(38.466+21.403+3.18-9.812-21.352)/215.938)/3", 0.20, "Derived",
               "近三年（FY2024–FY2026 年底）營運資金 ÷ 營收平均：營運資金＝應收＋存貨＋預付及其他流動資產 − 應付 − 應計及其他流動負債；FY2024、FY2025 取自 " + PR + "fourth-quarter-and-fiscal-2025，FY2026 取自 Q2 FY27 8-K 比較欄（14.7%、14.5%、14.8%）",
               "Q2 FY27（2026-07-26）56,024 ÷ 年化營收 385B＝14.6%（8-K）；Sens 低／高 10%／20%（Assumed）"),
        )):
    rows.append(_row)
inp("beta_u", "產業無槓桿 β（採用）：自算 US 半導體 同業中位數 Blume 調整（0.67 × 中位數＋0.33）", "x", None, 1.884, None, "Analogy",
    "自算產業 β：US 半導體 同業 13 家（NVDA AMD AVGO MRVL QCOM INTC MU ARM CRDO ALAB RMBS MTSI GFS）中位數（Yahoo Finance 含股利調整月收盤價 2021-11～2026-10 共 60 個月，對 S&P 500 迴歸，Hamada 去槓桿、現金修正）2.32 → Blume 調整 1.884",
    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）；取代 Damodaran 美國 Semiconductor 1.50（v0.3）")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務本金 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 稀釋股數 sh_v)", "與 WACC 權重同一口徑")
inp("blume_a", "Blume 調整係數（調整後 β＝a × 原始 β ＋ 1 − a）", "x", None, 0.67, None, "Derived", "Blume（1971）；Andy 2026-11-05 22:55", "—")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代 v0.3.1 的 beta_med（同業中位數 2.32；低＝× 0.8 再 Blume、高＝未調整）")
# v0.4（2026-12-24）：FY2028 起的營收校準係數（值由 data/inputs/in.csv 擁有；放在 In 頁價格列之後）
inp("k_f28", "營收校準係數 FY2028（1＝上游顆數 × 售價照單全收；FY2027 校準值 0.805）", "x", 0.805, 1.0, 1.1, "Assumed", "見輸入表", "見輸入表")
inp("k_f29", "營收校準係數 FY2029 起：情境 A（顆數＝賣方原始規劃）", "x", 0.805, 0.9, 1.0, "Assumed", "見輸入表", "見輸入表")
# v0.4：校準缺口來自「賣方原始顆數」。情境 B、C 的顆數由產業部署電力決定，不再乘缺口；情境 A 直接用 2028 年原始顆數，保留 k_f29
inp("k_f29bc", "營收校準係數 FY2029 起：情境 B、C（顆數已由產業部署電力決定）", "x", 0.805, 1.0, 1.1, "Assumed", "見輸入表", "見輸入表")
sec("O. NVIDIA 用的顆數係數（v0.4 新增；情境 B、C；讓 NVIDIA 與自研晶片加總後的產業部署電力不變）")
_NG, _NS = SIL.NAMES["SIF_DeployGW_Base"], {y: SIL.NAMES[f"SIF_DeployGW_Supply_{y}"] for y in (2028, 2029)}
_NI = {"bw": SIL.NAMES["SIF_it_GB"], "rb": SIL.NAMES["SIF_it_VR"], "ru": SIL.NAMES["SIF_it_RU"], "hp": SIL.NAMES["SIF_it_HP"]}   # 每顆 IT 資本支出（千美元）：上游用它把顆數換成部署電力
_nw = lambda y: "(" + "+".join(f"{_NI[p]:.6g}*u_{p}_{min(y, 2028) % 100}" + (f"*(1+g29_{p})" if y == 2029 else "") for p in ("bw", "rb", "ru", "hp")) + ")"
for _y in (2028, 2029):
    inp(f"unv{_y % 100}_A", f"情境 A：NVIDIA {_y} 顆數 ÷ 原始顆數", "x", None, f"=um{_y % 100}_A", None, "Derived", "＝全產業係數（情境 A 所有平台都照原始規劃，沒有分配問題）", "—")
for _y, _i, _lo in ((2028, 2, 0.546), (2029, 3, 0.428)):
    inp(f"unv{_y % 100}_B", f"情境 B：NVIDIA {_y} 顆數 ÷ 原始顆數", "x", _lo, f"={_NG[_i]!r}/{_NG[1]!r}*{_nw(2027)}/{_nw(_y)}", f"=um{_y % 100}_B", "Assumed",
        f"NVIDIA 占產業部署電力維持 2027 年的比重（約 63%）：產業部署 2027 年 {_NG[1]:.1f} GW → {_y} 年 {_NG[_i]:.1f} GW（Siliconomics {SIL.VERSION} SIF_DeployGW_Base，讀入不改）；各世代以上游每顆 IT 資本支出換算電力（SIF_it_*）",
        "和 Broadcom、Marvell、Astera Labs 三檔同一假設：自研晶片若維持 2027 年比重（係數 0.94／0.80），總量不變時 NVIDIA 就必須低於全產業平均係數。低＝自研晶片按原始規劃全部部署、AMD 維持比重時的餘額；高＝全產業同一係數（v0.3.16 以前；等於 NVIDIA 比重由 63% 升到 73%）")
for _y in (2028, 2029):
    inp(f"unv{_y % 100}_C", f"情境 C：NVIDIA {_y} 顆數 ÷ 原始顆數", "x", None, f"=MIN(unv{_y % 100}_B,{_NS[_y]!r}*um{_y % 100}_C/{_NG[1]!r}*{_nw(2027)}/{_nw(_y)})", None, "Assumed",
        "情境 C 的產業部署（原始規劃 × 情境 C 係數）× NVIDIA 維持 2027 年比重；不高於情境 B", "加上限的理由：上游情境 C 的 2029 年總量反而比情境 B 多約 8%，不加上限時保守情境會高於基準")

r = 4
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__, variant=(STAGE != "0.3.6" or V36P != {"sh", "tt", "ratio", "mw"}))   # 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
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


# ---------------- Q：實績與 FY2027 錨點（FY2026 四季、FY2027 Q1～Q3 實績；Q4 指引）；外部稽核優化 W3-4（2026-11-23）滾入 Q3 ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績（十億美元；EPS 為美元；股數為十億股）。會計年度 FY2026＝2025-02～2026-01。藍字＝輸入；黑字＝公式。實績取自 NVIDIA 8-K 新聞稿；第二來源＝後續季度新聞稿的比較欄（同一公司不同文件）"
Q["A2"] = "FY2027 錨點＝Q1～Q3 實績＋Q4 公司指引中點（J 欄，輸入見 In 頁 H 節；Q4 含多一週）。EPS 口徑：GAAP 扣除權益證券損益（一次性；權益證券損益 Q1 FY27 為 $15.9B、Q2 為 $7.8B、Q3 為 $1.8B），含股票薪酬；與公司自 Q1 FY27 起的新 non-GAAP 口徑（含 SBC）相近，差額見下方檢查列"
hdr(Q, 3, ["項目", "FY26 Q1（2025-02～04）", "FY26 Q2（～07）", "FY26 Q3（～10）", "FY26 Q4（～2026-01）", "FY2026 全年", "FY27 Q1（2026-02～04）", "FY27 Q2（～07）", "FY27 Q3（～10）", "FY27 Q4（指引中點）", "FY2027 錨點", "標記", "來源1（公司）", "來源2／說明"])
QS = {"B": "first-quarter-fiscal-2026", "C": "second-quarter-fiscal-2026", "D": "third-quarter-fiscal-2026", "E": "fourth-quarter-and-fiscal-2026", "G": "first-quarter-fiscal-2027", "H": "second-quarter-fiscal-2027", "I": "third-quarter-fiscal-2027"}
S1 = "NVIDIA 8-K 新聞稿（nvidianews.nvidia.com/news/nvidia-announces-financial-results-for-）：" + "；".join(f"{k}欄＝{v}" for k, v in QS.items())
S2 = "後續季度新聞稿比較欄交叉：Q1、Q4 FY26 見 Q1 FY27 稿；Q2 FY26 見 Q2 FY27 稿；Q3 FY26 見 Q4 FY26 稿；Q3 FY27（I 欄）第二來源＝同一 8-K 的 CFO Commentary（營收、營業成本、營業費用、其他收益、稀釋股數同值）"
ACT = "BCDEGHI"   # 外部稽核優化 W3-4（2026-11-23）：I 欄（FY27 Q3）改為實績
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", s1=S1, s2=S2, ann=None, ann27=None):
    """vals：{欄: 值或公式}；ann／ann27：F／K 欄公式（None＝SUM）。"""
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    if ann != "":
        Q[f"F{r}"] = ann or f"=SUM(B{r}:E{r})"; Q[f"F{r}"].number_format = fmt
    if ann27 != "":
        Q[f"K{r}"] = ann27 or f"=SUM(G{r}:J{r})"; Q[f"K{r}"].number_format = fmt
    Q.cell(r, 12, tag); Q.cell(r, 13, s1); Q.cell(r, 14, s2)
def act(vs): return dict(zip(ACT, vs))
qrow(4, "營收", {**act([44.062, 46.743, 57.006, 68.127, 81.615, 96.221, 115.844]), "J": "=q4_rev"}, tag="Verified／Interested-party（Q4 指引）")
qrow(5, "Data Center 營收（公司揭露，四捨五入到 0.1）", {**act([39.1, 41.1, 51.2, 62.3, 75.2, 89.0, 107.6]), "J": "=J4-J6"}, fmt="#,##0.0", tag="Verified／Derived（J）", s2=S2 + "；FY2026 合計 193.7＝公司全年值")
qrow(6, "Edge Computing 營收（＝營收 − Data Center）", {**{c: f"={c}4-{c}5" for c in "BCDEGHI"}, "J": "=I6*(1+edge_q)"}, fmt="#,##0.000", tag="Derived（實績）／Assumed（J）", s1="公司 Q1 FY27 起只揭露 Data Center 與 Edge Computing 兩個平台；FY26 各季 Edge＝營收 − Data Center（舊 Gaming＋ProViz＋Auto＋OEM 合計）", s2="Q1～Q3 FY27 公司官方 Edge 為 6.4、7.2、8.2（下一列核對）")
qrow(7, "  公司官方揭露的 Edge Computing（Q1～Q3 FY27）", {"G": 6.4, "H": 7.2, "I": 8.2}, fmt="#,##0.0", ann="", ann27="", tag="Verified", s1=PR + "first-quarter-fiscal-2027；" + PR + "second-quarter-fiscal-2027；" + PR + "third-quarter-fiscal-2027", s2="與上列推得值差 < 0.05（四捨五入）")
qrow(8, "毛利（GAAP）", {**act([26.668, 33.853, 41.849, 51.093, 61.157, 72.142, 86.676]), "J": "=J4*q4_gm"}, tag="Verified／Interested-party（J）")
qrow(9, "毛利率", {c: f"={c}8/{c}4" for c in "BCDEFGHIJK"}, fmt="0.0%", ann="", ann27="", tag="Derived", s1="—", s2="公司：Q1 FY26 60.5%（含 H20 費用 $4.5B）、FY2026 71.1%")
qrow(10, "營業費用（GAAP，R&D＋SG&A）", {**act([5.030, 5.413, 5.839, 6.794, 7.621, 8.408, 9.156]), "J": "=q4_opx"}, tag="Verified／Interested-party（J）")
qrow(11, "營業利益", {**act([21.638, 28.440, 36.010, 44.299, 53.536, 63.734, 77.520]), "J": "=J8-J10"}, tag="Verified／Derived（J）")
qrow(12, "檢查：毛利 − 營業費用 − 營業利益（實績應為 0）", {c: f"={c}8-{c}10-{c}11" for c in "BCDEGHI"}, fmt="0.000", tag="—", s1="—", s2="—")
qrow(13, "其他收益淨額（GAAP 合計，含權益證券損益）", act([0.272, 2.766, 1.926, 6.098, 16.367, 7.773, 1.497]), ann27="", tag="Verified")
qrow(14, "  其中：權益證券淨損益（一次性，排除）", act([-0.175, 2.247, 1.354, 5.491, 15.936, 7.771, 1.767]), ann27="", tag="Verified", s1=S1 + "（non-GAAP 調節表「Gains from equity securities, net」）")
qrow(15, "其他收益淨額（不含權益證券損益）", {**{c: f"={c}13-{c}14" for c in "BCDEGHI"}, "J": "=q_oth"}, tag="Derived／Assumed（J）", s1="GAAP 合計 − 權益證券損益；利息收入、利息費用與其他", s2="公司 non-GAAP 其他收益：Q1 FY26 0.45、Q2 0.52、Q4 0.62、Q1 FY27 0.46、Q2 FY27 0.30、Q3 FY27 0.25（另含股息收入等調節；Q3 調節表另有 Other 0.523 加回，本列不加回，故 Q3 為 −0.270）")
qrow(16, "稅前利益（不含權益證券損益）", {c: f"={c}11+{c}15" for c in "BCDEGHIJ"}, tag="Derived")
qrow(17, "所得稅（GAAP）", act([3.135, 4.784, 6.026, 7.437, 11.582, 11.819, 13.730]), ann27="", tag="Verified")
qrow(18, "稅前利益（GAAP）", {c: f"={c}11+{c}13" for c in "BCDEGHI"}, ann27="", tag="Derived", s1="營業利益＋其他收益淨額", s2="公司 Q1 FY27 69.903、Q2 71.507、Q3 79.017")
qrow(19, "有效稅率", {**{c: f"={c}17/{c}18" for c in "BCDEGHI"}, "J": "=tx_27", "F": "=F17/F18", "K": "=1-K20/K16"}, fmt="0.0%", ann="", ann27="", tag="Derived／Interested-party（FY2027 全年 16.0–18.0%）", s1="GAAP 稅 ÷ GAAP 稅前；K 欄為扣除權益證券損益後的全年有效稅率（實績季用 GAAP 有效稅率套用在不含損益的稅前利益）", s2="公司：FY2027 全年 GAAP／non-GAAP 稅率 16.0%–18.0%")
qrow(20, "淨利（不含權益證券損益）＝稅前 ×（1 − 有效稅率）", {c: f"={c}16*(1-{c}19)" for c in "BCDEGHIJ"}, tag="Derived")
qrow(21, "稀釋股數（十億股）", {**act([24.611, 24.532, 24.483, 24.432, 24.391, 24.285, 24.186]), "J": "=I21*(1+q_sh)"}, fmt="#,##0.000", ann="=AVERAGE(B21:E21)", ann27="=AVERAGE(G21:J21)", tag="Verified／Derived（J）")
qrow(22, "EPS（不含權益證券損益，美元）", {**{c: f"={c}20/{c}21" for c in "BCDEGHIJ"}, "F": "=F20/F21", "K": "=K20/K21"}, fmt="0.000", ann="", ann27="", tag="Derived", s1="淨利（不含權益證券損益）÷ 稀釋股數", s2="FY2027 Q4 為指引與假設推得")
qrow(23, "淨利（GAAP，公司）", act([18.775, 26.422, 31.910, 42.960, 58.321, 59.688, 65.287]), ann27="", tag="Verified")
qrow(24, "EPS（GAAP 稀釋，公司）", act([0.76, 1.08, 1.30, 1.76, 2.39, 2.46, 2.70]), fmt="0.00", ann=4.90, ann27="", tag="Verified", s2=S2 + "；FY2026 全年 4.90（公司）")
Q["F24"].font = BLUE
qrow(25, "EPS（non-GAAP 稀釋，新口徑含 SBC；Q3 FY26 官方重編值：未找到）", {"B": 0.78, "C": 1.01, "E": 1.59, "G": 1.87, "H": 2.22, "I": 2.68}, fmt="0.00", ann="", ann27="", tag="Verified", s1="Q1 FY27 稿對帳表（Q1、Q4 FY26、Q1 FY27）；Q2 FY27 稿對帳表（Q2 FY26、Q2 FY27）；Q3 FY27 稿對帳表（Q3 FY27）", s2="舊口徑（排除 SBC）原值：0.81、1.05、1.30、1.62；FY2026 4.77")
qrow(26, "股票薪酬 SBC（現金流量表）", act([1.474, 1.624, 1.655, 1.633, 1.928, 2.027, 2.088]), ann27="", tag="Verified")
qrow(27, "檢查：GAAP 淨利 − (GAAP 稅前 − 稅)（應為 0）", {c: f"={c}23-({c}18-{c}17)" for c in "BCDEGHI"}, fmt="0.000", ann="", ann27="", tag="—", s1="—", s2="—")
qrow(28, "檢查：EPS（不含權益證券損益）− non-GAAP EPS（新口徑）", {c: f"={c}22-{c}25" for c in "BCEGHI"}, fmt="0.000", ann="", ann27="", tag="—", s1="差額來自收購相關成本、其他調節項與稅", s2="Q1、Q2 FY27 差 −0.03～−0.02，Q3 差 −0.04（Q3 調節表 Other 0.523 公司加回、本模型不加回）：本模型 EPS 口徑可近似公司新 non-GAAP")
qrow(29, "檢查：FY2026 四季合計 − 公司全年值（營收 215.938、營業利益 130.387，應為 0）", {"F": "=(F4-215.938)+(F11-130.387)"}, fmt="0.000", ann="", ann27="", tag="—", s1="—", s2="—")
for nm, rr in (("rev", 4), ("dc", 5), ("edge", 6), ("gp", 8), ("opx", 10), ("oi", 11), ("oth", 15), ("ni", 20), ("sh", 21), ("eps", 22)):
    defname(f"a26_{nm}", f"Q!$F${rr}"); defname(f"a27_{nm}", f"Q!$K${rr}")
defname("a27_etr", "Q!$K$19")
Q.cell(31, 1, "FY2027 錨點與共識、指引的距離（參考；校準時未使用共識）").font = BOLD
Q.cell(32, 1, "FY2027 營收 ÷ 共識營收 − 1"); Q["B32"] = "=K4/cons_rev27-1"; Q["B32"].number_format = "0.0%"
Q.cell(33, 1, "FY2027 EPS（不含權益證券損益）÷ 共識 EPS − 1"); Q["B33"] = "=K22/cons_eps27-1"; Q["B33"].number_format = "0.0%"
Q.cell(34, 1, "FY2027 營收年增"); Q["B34"] = "=K4/F4-1"; Q["B34"].number_format = "0.0%"
Q.cell(35, 1, "FY2027 營業費用年增"); Q["B35"] = "=K10/F10-1"; Q["B35"].number_format = "0.0%"
Q.cell(36, 1, "營業費用彈性（營業費用年增 ÷ 營收年增；In 頁 phi 的依據）"); Q["B36"] = "=B35/B34"; Q["B36"].number_format = "0.00"
Q.column_dimensions["A"].width = 62
for c in "BCDEFGHIJK": Q.column_dimensions[c].width = 14
Q.column_dimensions["L"].width = 24; Q.column_dimensions["M"].width = 90; Q.column_dimensions["N"].width = 70
Q.freeze_panes = "B4"

# ---------------- Units：加速器顆數（三情境）、金額份額（可重用函式 accel_share）、售價、校準 ----------------
CYS = (2026, 2027, 2028, 2029)
cyc = lambda y: chr(ord("C") + y - 2026)          # Units 的日曆年欄：C＝2026 … F＝2029
def uexp(k, y, s):
    if y <= 2027: return f"u_{k}_{y % 100}"
    if y == 2028: return f"u_{k}_28*um28_{s}"
    return f"u_{k}_28*(1+g29_{k})*um29_{s}"
NVU = lambda t, s: re.sub(r"\bum(2[89])_" + s, r"unv\1_" + s, t) if s in ("B", "C") else t   # v0.4：NVIDIA 自己的顆數與網通用 NVIDIA 係數；Units 頁產業金額份額仍用上游的全產業係數
UN = wb.create_sheet("Units")
UN["A1"] = "Units — 加速器顆數（百萬顆；日曆年；與 HBM、台積電、網通模型同一份）與金額份額（模組層級每顆價 × 顆數）。NVIDIA 會計年度 FY(t) 對照日曆年 t−1（FY2027＝CY2026 … FY2030＝CY2029）"
hdr(UN, 3, ["項目", "單位", "CY2026（FY2027）", "CY2027（FY2028）", "CY2028（FY2029）", "CY2029（FY2030）", "說明"])
PRICE = {"bw": "pm_bw", "rb": "pm_rb", "ru": "pm_ru", "hp": "pm_hp", "amd": "pa_amd", "tpu": "pa_tpu", "trn": "pa_trn", "oth": "pa_oth"}
ycols = {y: cyc(y) for y in CYS}
SHR = {}; ur = 4
for s in SC:
    ttl = {"A": "情境 A：基準", "B": "情境 B：2028 顆數 ×0.8、2029 ×0.85", "C": "情境 C：2028–29 顆數 ×0.6"}[s]
    units = {(p, y): uexp(p, y, s) for p in PLAT for y in CYS}
    ur, SHR[s] = AS.write_share_block(UN, ur, ttl, CYS, ycols, units, PRICE, PLAT, PNAME)
UN.cell(ur, 1, "金額份額的口徑：各平台「模組層級」每顆價（NVIDIA＝GPU 模組價；AMD、ASIC＝每顆晶片價；皆 In 頁 B、J 節），不含系統加價與網通，故為加速器晶片的金額份額。ASIC 單價為 Assumed／Interested-party，份額的區間見 Sens（ASIC 金額份額 ±5 個百分點）。").font = BOLD
ur += 2
UN.cell(ur, 1, "每顆運算售價（基準，2026 記憶體價）＝GPU 模組＋CPU＋LPDDR＋k_tray × 匣級加價（US$K）").font = BOLD; ur += 1
hdr(UN, ur, ["平台", "單位", "模組", "CPU", "LPDDR", "匣級加價 × k_tray", "合計 pb"]); ur += 1
PBR = {}
for p in NVP:
    UN.cell(ur, 1, PNAME[p]); UN.cell(ur, 2, "US$K")
    for col, f in zip("CDEF", (f"=pm_{p}", f"=pcpu_{p}", f"=plp_{p}", f"=k_tray*pres_{p}")):
        UN[f"{col}{ur}"] = f; UN[f"{col}{ur}"].number_format = "0.00"
    UN[f"G{ur}"] = f"=SUM(C{ur}:F{ur})"; UN[f"G{ur}"].number_format = "0.00"
    PBR[p] = ur; ur += 1
ur += 1
CAL_ROW = ur   # 校準區塊（引擎建好後填）
UN.column_dimensions["A"].width = 56; UN.column_dimensions["B"].width = 16
for c in "CDEF": UN.column_dimensions[c].width = 18
UN.column_dimensions["G"].width = 70

# ---------------- 引擎：一個情境的完整推導（PL 與 Sens 共用，確保一致） ----------------
FYS = (2026, 2027, 2028, 2029, 2030); FC = {2026: "C", 2027: "D", 2028: "E", 2029: "F", 2030: "G"}
BU = (2027, 2028, 2029, 2030)   # 有「由下而上」推導的會計年度（CY＝FY−1）
DEFP = dict(scn="A", flat29=False, krec="k_rec", cnh="c_nh", uf="1", nvm=None, abs="abs_mem", cn="0", opxa="0", pf="1", pm_bw="pm_bw", pm_rb="pm_rb", pm_ru="pm_ru", pm_hp="pm_hp", wta=None)
for _k, _v in OVR.items():
    if _k.startswith("_P:"): DEFP[_k[3:]] = _v
DEFP["krpath"] = {2027: "k_rec", 2028: "k_f28", 2029: "k_f29", 2030: "k_f29"}; DEFP["krpathBC"] = {2027: "k_rec", 2028: "k_f28", 2029: "k_f29bc", 2030: "k_f29bc"}   # v0.4（2026-12-24）：校準缺口不再全額延續到 FY2028 之後（In 頁 N 節；原基準＝k_rec 持續，保留為 Sens 低案）
if "_krdecay" in OVR:   # 原則 48：k_rec 自 FY2028 起線性衰減、FY2030 回到 1（Sens 案例）
    DEFP["krpath"] = ({y: "k_rec" for y in (2027, 2028, 2029, 2030)} if OVR["_krdecay"] == "lo" else {2027: "k_rec", 2028: "k_f28_hi", 2029: "k_f29_hi", 2030: "k_f29_hi"})
    DEFP["krpathBC"] = DEFP["krpath"] if OVR["_krdecay"] == "lo" else {2027: "k_rec", 2028: "k_f28_hi", 2029: "k_f29bc_hi", 2030: "k_f29bc_hi"}
import coord_post as CO   # 三層協調試作（2026-11-14；規則 v1.1 C4）：另一側讀數建置（nvidia/coord_alt.py）情境 B、C 於 CY2027 起產業量 × co_r_<yy>（情境 A 不縮放）
if "_coord" in OVR:   # 另一側讀數：情境 B、C 的產業量 × co_r；情境 A 定義即供給側讀數，不隨讀數縮放（chat 端 2026-11-14）
    DEFP["wta"] = dict(CO.WTA_CO); DEFP["wta_skipA"] = True
if "_absorb" in OVR:
    DEFP["nvs"] = (lambda c, s_, _alt="_coord" in OVR: CO.absorb_factor(c, s_, _alt))
def W(fy, f):
    """原則 49：會計年度值＝11/12 × CY(t−1)＋1/12 × CY(t)；上游只到 CY2029，FY2030 的 1/12 以 CY2029 代替（持平近似，不引入新假設）"""
    c0 = fy - 1; c1 = min(c0 + 1, 2029)
    return f"(11/12*({f(c0)})+1/12*({f(c1)}))"
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, ["項目", "單位", "FY2026A", "FY2027", "FY2028", "FY2029", "FY2030", "說明"]); r += 1
    def row(key, label, unit, fs, fmt="#,##0.0", note=""):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit)
        for col, f in fs.items():
            ws[f"{col}{r}"] = f; ws[f"{col}{r}"].number_format = fmt
        ws.cell(r, 8, note); R[key] = r; r += 1
    def sec_(t):
        nonlocal r
        ws.cell(r, 1, t).font = BOLD; r += 1
    cy = lambda fy: fy - 1
    c_ = lambda fy: FC[fy]
    cyu = lambda fy: 2028 if (P["flat29"] and cy(fy) == 2029) else cy(fy)   # flat29：CY2029 顆數與 CY2028 持平（FY2030 顆數持平）
    cym = lambda c: 2028 if (P["flat29"] and c == 2029) else c
    sec_("A. 由下而上（C 欄空白；D＝FY2027≈CY2026 … G＝FY2030≈CY2029；顆數為「認列顆數」＝市場層顆數 × k_rec，FY2027 的 Data Center 營收與毛利率因此等於錨點；v0.4 起 FY2028 改乘 k_f28；FY2029 起情境 A 乘 k_f29、情境 B 與 C 乘 k_f29bc，見 In 頁）")
    def ufx(fy):
        parts = [P["krpath" if s == "A" else "krpathBC"][fy] if (P.get("krpath") and P["krec"] == "k_rec") else P["krec"]]
        if cy(fy) >= 2027:
            parts.append(P["uf"])
            if P["nvm"]: parts.append(P["nvm"](cy(fy)))
            if P["wta"] and not (P.get("wta_skipA") and s == "A"): parts.append(P["wta"][cy(fy)])   # Wattonomics 錨定／另一側讀數（情境 A＝供給側讀數，另一側讀數建置不縮放）
            if P.get("nvs"): parts.append(P["nvs"](cy(fy), s))   # v0.3.8 試作：總量缺口全由 NVIDIA 吸收（coord_alt.py 的 _absorb 建置）
        return "*".join(parts) or "1"
    row("ufac", "NVIDIA 認列顆數乘數（k_rec × Sens 乘數）", "x", {c_(fy): "=" + ufx(fy) for fy in BU}, fmt="0.000")
    for p in NVP:
        row("u_" + p, f"{PNAME[p]} 認列顆數", "百萬顆", {c_(fy): (f"={NVU(W(fy, lambda c: uexp(p, cym(c), s)), s)}*{c_(fy)}{R['ufac']}" if MW else f"=({NVU(uexp(p, cyu(fy), s), s)})*{c_(fy)}{R['ufac']}") for fy in BU}, fmt="0.00")
    row("nvu", "NVIDIA 認列顆數合計", "百萬顆", {c_(fy): f"=SUM({c_(fy)}{R['u_bw']}:{c_(fy)}{R['u_hp']})" for fy in BU}, fmt="0.00", note="2026＝7.6、2027＝9.7、2028＝9.5（A）")
    pb = lambda p: f"({P['pm_' + p]}+pcpu_{p}+plp_{p}+k_tray*pres_{p})"
    hb = lambda p, fy: f"hbm_{s}_{cy(fy) % 100}/hbm_{s}_26"
    cx = lambda fy: f"cdx_{s}_{cy(fy) % 100}/cdx_{s}_26"
    gbx = lambda p, fy: f"gb_{p}_{min(cy(fy), 2028) % 100}"
    if MW:   # 數量與單價分別以月數加權（近似：數量 × 單價的交叉項不分年）
        gw = lambda p, fy: W(fy, lambda c: f"gb_{p}_{min(c, 2028) % 100}")
        ghw = lambda p, fy: W(fy, lambda c: f"gb_{p}_{min(c, 2028) % 100}*hbm_{s}_{c % 100}/hbm_{s}_26")
        cxw = lambda fy: W(fy, lambda c: f"cdx_{s}_{c % 100}/cdx_{s}_26")
        for p in NVP:
            row("px_" + p, f"{PNAME[p]} 每顆售價", "US$K", {c_(fy): f"={P['pf']}*{pb(p)}+(1-{P['abs']})*(hpx_{p}*({ghw(p, fy)}-{gw(p, fy)})/1000+plp_{p}*({cxw(fy)}-1))" for fy in BU}, fmt="0.00",
                note="基準價 ＋ (1−吸收比例) ×（HBM 與 LPDDR 相對 2026 的成本增加；會計年度＝11/12 × CY(t−1)＋1/12 × CY(t)）" if p == "bw" else "")
        for p in NVP:
            row("hc_" + p, f"{PNAME[p]} 每顆 HBM 成本", "US$K", {c_(fy): f"=hpx_{p}*{ghw(p, fy)}/1000" for fy in BU}, fmt="0.00",
                note="容量 × 2026 合約價 × 情境別 HBM 價格指數（markets/memory；月數加權）" if p == "bw" else "")
        for p in NVP:
            row("cg_" + p, f"{PNAME[p]} 每顆成本", "US$K", {c_(fy): f"={P['pf']}*{P['cnh']}*{pb(p)}+{c_(fy)}{R['hc_' + p]}+plp_{p}*({cxw(fy)}-1)" for fy in BU}, fmt="0.00",
                note="非 HBM 成本（基準價 × c_nh，FY2027 校準）＋ HBM 成本 ＋ LPDDR 成本增加（每顆；顆數另乘 k_rec）" if p == "bw" else "")
    for p in (() if MW else NVP):
        row("px_" + p, f"{PNAME[p]} 每顆售價", "US$K", {c_(fy): f"={P['pf']}*{pb(p)}+(1-{P['abs']})*({gbx(p, fy)}*hpx_{p}*({hb(p, fy)}-1)/1000+plp_{p}*({cx(fy)}-1))" for fy in BU}, fmt="0.00",
            note="基準價 ＋ (1−吸收比例) ×（HBM 與 LPDDR 相對 2026 的成本增加）" if p == "bw" else "")
    for p in (() if MW else NVP):
        row("hc_" + p, f"{PNAME[p]} 每顆 HBM 成本", "US$K", {c_(fy): f"={gbx(p, fy)}*hpx_{p}*{hb(p, fy)}/1000" for fy in BU}, fmt="0.00",
            note="容量 × 2026 合約價 × 情境別 HBM 價格指數（markets/memory）" if p == "bw" else "")
    for p in (() if MW else NVP):
        row("cg_" + p, f"{PNAME[p]} 每顆成本", "US$K", {c_(fy): f"={P['pf']}*{P['cnh']}*{pb(p)}+{c_(fy)}{R['hc_' + p]}+plp_{p}*({cx(fy)}-1)" for fy in BU}, fmt="0.00",
            note="非 HBM 成本（基準價 × c_nh，FY2027 校準）＋ HBM 成本 ＋ LPDDR 成本增加（每顆；顆數另乘 k_rec）" if p == "bw" else "")
    for p in NVP:
        row("r_" + p, f"{PNAME[p]} 運算營收", "US$B", {c_(fy): f"={c_(fy)}{R['u_' + p]}*{c_(fy)}{R['px_' + p]}" for fy in BU})
    row("comp", "運算營收（Σ 顆數 × 每顆售價）", "US$B", {c_(fy): f"=SUM({c_(fy)}{R['r_bw']}:{c_(fy)}{R['r_hp']})" for fy in BU})
    row("compc", "運算成本", "US$B", {c_(fy): "=" + "+".join(f"{c_(fy)}{R['u_' + p]}*{c_(fy)}{R['cg_' + p]}" for p in NVP) for fy in BU})
    row("hbmc", "其中 HBM 成本", "US$B", {c_(fy): "=" + "+".join(f"{c_(fy)}{R['u_' + p]}*{c_(fy)}{R['hc_' + p]}" for p in NVP) for fy in BU})
    row("cn", "中國資料中心運算營收（基準為 0＝公司指引假設；Sens 列恢復）", "US$B", {c_(fy): ("=" + P["cn"] if fy >= 2028 else "=0") for fy in BU})
    row("cnc", "中國部分成本（毛利率同運算）", "US$B", {c_(fy): f"={c_(fy)}{R['cn']}*{c_(fy)}{R['compc']}/{c_(fy)}{R['comp']}" for fy in BU})
    umx = lambda fy: {2026: "1", 2027: "1", 2028: NVU(f"um28_{s}", s), 2029: NVU(f"um29_{s}", s)}[cyu(fy)]
    umc = lambda c: {2026: "1", 2027: "1", 2028: NVU(f"um28_{s}", s), 2029: NVU(f"um29_{s}", s)}[cym(c)]
    row("net", "NVIDIA 網通營收（本模型歸屬 × 情境顆數係數 × 乘數）", "US$B", {c_(fy): (f"={W(fy, lambda c: f'net_{cym(c) % 100}*{umc(c)}')}*{c_(fy)}{R['ufac']}" if MW else f"=net_{cyu(fy) % 100}*{umx(fy)}*{c_(fy)}{R['ufac']}") for fy in BU}, note="markets/network；網通金額與 NVIDIA 顆數成正比" + ("（月數加權）" if MW else ""))
    row("netc", "網通成本（c_net × 營收）", "US$B", {c_(fy): f"=c_net*{c_(fy)}{R['net']}" for fy in BU})
    row("edge", "Edge Computing 營收", "US$B", {"D": "=a27_edge", **{c_(fy): f"={c_(fy - 1)}{r}*(1+eg)" for fy in BU[1:]}})
    row("edgec", "Edge 成本", "US$B", {c_(fy): f"=(1-gm_edge)*{c_(fy)}{R['edge']}" for fy in BU})
    row("bur", "由下而上營收合計", "US$B", {c_(fy): f"={c_(fy)}{R['comp']}+{c_(fy)}{R['cn']}+{c_(fy)}{R['net']}+{c_(fy)}{R['edge']}" for fy in BU})
    row("buc", "由下而上成本合計", "US$B", {c_(fy): f"={c_(fy)}{R['compc']}+{c_(fy)}{R['cnc']}+{c_(fy)}{R['netc']}+{c_(fy)}{R['edgec']}" for fy in BU})
    row("bugm", "由下而上毛利率", "%", {c_(fy): f"=1-{c_(fy)}{R['buc']}/{c_(fy)}{R['bur']}" for fy in BU}, fmt="0.0%", note="FY2027 ＝ 錨點毛利率（c_nh 校準的恆等式，非獨立檢驗；對照區塊 k_rec＝1 時用 c_nh_p）")
    row("hbmr", "HBM 成本占由下而上營收", "%", {c_(fy): f"={c_(fy)}{R['hbmc']}/{c_(fy)}{R['bur']}" for fy in BU}, fmt="0.0%")
    sec_("B. 報告值（FY2026A、FY2027 為實績與錨點；FY2028 起為由下而上）")
    row("rev", "營收", "US$B", {"C": "=a26_rev", "D": "=a27_rev", **{c_(fy): f"={c_(fy)}{R['bur']}" for fy in BU[1:]}})
    row("dc", "  Data Center（運算＋網通＋中國）", "US$B", {"C": "=a26_dc", "D": "=a27_dc", **{c_(fy): f"={c_(fy)}{R['comp']}+{c_(fy)}{R['cn']}+{c_(fy)}{R['net']}" for fy in BU[1:]}})
    row("edger", "  Edge Computing", "US$B", {"C": "=a26_edge", "D": "=a27_edge", **{c_(fy): f"={c_(fy)}{R['edge']}" for fy in BU[1:]}})
    row("g", "營收年增", "%", {c_(fy): f"={c_(fy)}{R['rev']}/{c_(fy - 1)}{R['rev']}-1" for fy in FYS[1:]}, fmt="0.0%")
    row("gp", "毛利", "US$B", {"C": "=a26_gp", "D": "=a27_gp", **{c_(fy): f"={c_(fy)}{R['rev']}-{c_(fy)}{R['buc']}" for fy in BU[1:]}})
    row("gm", "毛利率", "%", {c_(fy): f"={c_(fy)}{R['gp']}/{c_(fy)}{R['rev']}" for fy in FYS}, fmt="0.0%")
    row("opb", "營業費用（基準路徑）", "US$B", {"C": "=a26_opx", "D": "=a27_opx", **{c_(fy): f"={c_(fy - 1)}{r}*(1+MAX(g_opx_min,phi*{c_(fy)}{R['g']}))" for fy in BU[1:]}}, note="前一年 ×（1＋MAX(下限, 彈性 × 營收年增)）")
    row("opx", "營業費用", "US$B", {"C": f"=C{R['opb']}", "D": f"=D{R['opb']}", **{c_(fy): f"={c_(fy)}{R['opb']}+{P['opxa']}*{c_(fy)}{R['rev']}" for fy in BU[1:]}})
    row("oi", "營業利益", "US$B", {c_(fy): f"={c_(fy)}{R['gp']}-{c_(fy)}{R['opx']}" for fy in FYS})
    row("oim", "營業利益率", "%", {c_(fy): f"={c_(fy)}{R['oi']}/{c_(fy)}{R['rev']}" for fy in FYS}, fmt="0.0%")
    row("oth", "其他收益淨額（不含權益證券損益）", "US$B", {"C": "=a26_oth", "D": "=a27_oth", **{c_(fy): "=oth_f" for fy in BU[1:]}}, fmt="0.00")
    row("etr", "有效稅率", "%", {"C": f"=1-a26_ni/(a26_oi+a26_oth)", "D": "=a27_etr", **{c_(fy): "=tx_f" for fy in BU[1:]}}, fmt="0.0%")
    row("ni", "淨利（不含權益證券損益）", "US$B", {"C": "=a26_ni", "D": "=a27_ni", **{c_(fy): f"=({c_(fy)}{R['oi']}+{c_(fy)}{R['oth']})*(1-{c_(fy)}{R['etr']})" for fy in BU[1:]}})
    row("sh", "稀釋股數", "十億股", {"C": "=a26_sh", "D": "=a27_sh", **{c_(fy): f"={c_(fy - 1)}{r}*(1+sh_g)" for fy in BU[1:]}}, fmt="0.000")
    row("eps", "EPS（不含權益證券損益）", "US$", {c_(fy): f"={c_(fy)}{R['ni']}/{c_(fy)}{R['sh']}" for fy in FYS}, fmt="0.00")
    row("epsg", "EPS 年增", "%", {c_(fy): f"={c_(fy)}{R['eps']}/{c_(fy - 1)}{R['eps']}-1" for fy in FYS[1:]}, fmt="0.0%")
    R["end"] = r
    return R

# ---------------- PL：三情境 ----------------
PL = wb.create_sheet("PL")
PL["A1"] = "PL — NVIDIA 損益（US$B；FY2026A、FY2027 為實績與錨點，FY2028 起為模型，顆數用認列顆數＝市場層顆數 × k_rec）。FY(t)≈CY(t−1)。三情境各一個完整推導區塊（本頁下方），頂端為摘要。FY2027、FY2028 三情境幾乎相同（情境係數從 CY2028＝FY2029 才開始；FY2028 的差在 B、C 的 LPDDR 成本）"
PB = {}; r0 = 70
for s in SC:
    PB[s] = engine(PL, r0, {"A": "情境 A：原始顆數（顆數係數 1.0；v0.12 起本庫基準＝情境 B）", "B": "情境 B：CY2028 顆數 ×0.8、CY2029 ×0.85", "C": "情境 C：CY2028–29 顆數 ×0.6"}[s], scn=s)
    r0 = PB[s]["end"] + 2
PB0 = engine(PL, r0, "對照：v0.1 基準（k_rec＝1，未校準；FY2027 由下而上高於錨點；c_nh_p 為 v0.1 的毛利率校準）", scn="A", krec="1", cnh="c_nh_p")
hdr(PL, 3, ["情境／項目", "單位", "FY2026A", "FY2027", "FY2028", "FY2029", "FY2030", "說明"])
sr = 4; SUMR = {}
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in (("rev", "營收", "US$B", "#,##0.0"), ("g", "  營收年增", "%", "0.0%"), ("dc", "  Data Center", "US$B", "#,##0.0"), ("edger", "  Edge Computing", "US$B", "#,##0.0"),
                                ("gm", "毛利率", "%", "0.0%"), ("oi", "營業利益", "US$B", "#,##0.0"), ("oim", "營業利益率", "%", "0.0%"), ("ni", "淨利（不含權益證券損益）", "US$B", "#,##0.0"),
                                ("eps", "EPS（不含權益證券損益）", "US$", "0.00"), ("epsg", "  EPS 年增", "%", "0.0%")):
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for fy in FYS:
            if key in ("g", "epsg") and fy == 2026: continue
            PL[f"{FC[fy]}{sr}"] = f"={FC[fy]}{PB[s][key]}"; PL[f"{FC[fy]}{sr}"].number_format = fmt
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
PL.cell(sr, 1, "核對（應為 0）：FY2027 由下而上毛利率 − 錨點毛利率；FY2027 由下而上營收 − 錨點營收（k_rec、c_nh 校準恆等式）").font = BOLD; sr += 1
PL.cell(sr, 1, "  情境 A：毛利率差"); PL[f"D{sr}"] = f"=D{PB['A']['bugm']}-D{PB['A']['gm']}"; PL[f"D{sr}"].number_format = "0.0000"; CHK_ROW = sr; sr += 1
PL.cell(sr, 1, "  情境 A：營收差（US$B）"); PL[f"D{sr}"] = f"=D{PB['A']['bur']}-a27_rev"; PL[f"D{sr}"].number_format = "0.0000"
PL.column_dimensions["A"].width = 60; PL.column_dimensions["B"].width = 14; PL.column_dimensions["H"].width = 70
for c in "CDEFG": PL.column_dimensions[c].width = 13

# ---------------- Units 的校準區塊（引擎建好後填）：k_rec、c_nh、c_nh_p、pf_cal ----------------
A_ = PB["A"]; Z_ = PB0
UN.cell(CAL_ROW, 1, "校準（只用公司已發生的實績與當年指引：FY2027 錨點的 Data Center 營收與毛利率；不用共識、不用公司對 FY2028 的預測）").font = BOLD
cal = CAL_ROW + 1
pbraw = "+".join(f"u_{p}_26*(pm_{p}+pcpu_{p}+plp_{p}+k_tray*pres_{p})" for p in NVP)
UN.cell(cal, 1, "NVIDIA 認列顆數係數 k_rec ＝ 錨點 Data Center 營收 ÷ （市場層顆數 × 基準售價的運算營收 ＋ 網通歸屬）（FY2027；營收與成本同比例縮放）"); UN.cell(cal, 2, "x")
UN[f"C{cal}"] = f"=a27_dc/(PL!D{Z_['comp']}+PL!D{Z_['net']})" if MW else f"=a27_dc/({pbraw}+net_26)"; UN[f"C{cal}"].number_format = "0.0000"
UN.cell(cal, 7, "Derived：以已發生的實績校準，只用於 FY2027；FY2028 起改用 In 頁 k_f28、k_f29、k_f29bc（v0.4）。不改 markets/memory 的共用顆數（市場層顆數維持原值，只在本模型內縮放）。顆數層與售價層無法分開識別，k_rec 是兩者的合併係數；k_tray 變動時 k_rec 隨之重算，營收水準不變")
defname("k_rec", f"Units!$C${cal}"); UN[f"D{cal}"] = "Derived"; K_ROW = cal
pbu = "+".join(f"PL!D{A_['u_' + p]}*(pm_{p}+pcpu_{p}+plp_{p}+k_tray*pres_{p})" for p in NVP)
UN.cell(cal + 1, 1, "非 HBM 成本占基準售價 c_nh ＝ [(1−錨點毛利率) × 由下而上營收 − HBM 成本 − 網通成本 − Edge 成本] ÷ Σ 認列顆數 × 基準售價（FY2027）"); UN.cell(cal + 1, 2, "x")
_lpd = lambda B_: ("-(" + "+".join(f"PL!D{B_['u_' + p]}*plp_{p}" for p in NVP) + ")*(" + W(2027, lambda c: f"cdx_A_{c % 100}/cdx_A_26") + "-1)") if MW else ""
UN[f"C{cal+1}"] = f"=((1-a27_gp/a27_rev)*PL!D{A_['bur']}-PL!D{A_['hbmc']}-PL!D{A_['netc']}-PL!D{A_['edgec']}{_lpd(A_)})/({pbu})"
UN[f"C{cal+1}"].number_format = "0.0000"; UN.cell(cal + 1, 7, "Derived：讓 FY2027 由下而上的毛利率等於錨點毛利率；FY2028 起的毛利率變化來自 HBM／LPDDR 成本、世代與顆數組合、吸收比例")
defname("c_nh", f"Units!$C${cal+1}")
pbz = "+".join(f"PL!D{Z_['u_' + p]}*(pm_{p}+pcpu_{p}+plp_{p}+k_tray*pres_{p})" for p in NVP)
UN.cell(cal + 2, 1, "c_nh_p（v0.1 的毛利率校準，k_rec＝1；只供 Sens 對照案例用）"); UN.cell(cal + 2, 2, "x")
UN[f"C{cal+2}"] = f"=((1-a27_gp/a27_rev)*PL!D{Z_['bur']}-PL!D{Z_['hbmc']}-PL!D{Z_['netc']}-PL!D{Z_['edgec']}{_lpd(Z_)})/({pbz})"
UN[f"C{cal+2}"].number_format = "0.0000"; UN.cell(cal + 2, 7, "Derived；公式同 c_nh，但取對照區塊（未校準顆數）")
defname("c_nh_p", f"Units!$C${cal+2}")
UN.cell(cal + 3, 1, "FY2027 未校準由下而上 Data Center 營收（k_rec＝1；運算＋網通）"); UN.cell(cal + 3, 2, "US$B")
UN[f"C{cal+3}"] = f"=PL!D{Z_['comp']}+PL!D{Z_['net']}"; UN[f"C{cal+3}"].number_format = "0.0"
UN.cell(cal + 4, 1, "FY2027 錨點 Data Center 營收（公司）"); UN.cell(cal + 4, 2, "US$B"); UN[f"C{cal+4}"] = "=a27_dc"; UN[f"C{cal+4}"].number_format = "0.0"
UN.cell(cal + 5, 1, "未校準差額（未校準 ÷ 錨點 − 1）"); UN.cell(cal + 5, 2, "%"); UN[f"C{cal+5}"] = f"=C{cal+3}/C{cal+4}-1"; UN[f"C{cal+5}"].number_format = "0.0%"
UN.cell(cal + 5, 7, "差額來源待查（顆數層或售價層）：見 Recon B2 節")
UN.cell(cal + 6, 1, "FY2027 認列後 Data Center 營收（k_rec 校準後；應等於錨點）"); UN.cell(cal + 6, 2, "US$B")
UN[f"C{cal+6}"] = f"=PL!D{A_['comp']}+PL!D{A_['net']}"; UN[f"C{cal+6}"].number_format = "0.0"
UN.cell(cal + 7, 1, "售價整體係數 pf_cal ＝ (錨點 Data Center − 未校準網通) ÷ 未校準運算（Derived；v0.1 的作法，只在 Sens 當對照案例，不進基準）"); UN.cell(cal + 7, 2, "x")
UN[f"C{cal+7}"] = f"=(a27_dc-PL!D{Z_['net']})/PL!D{Z_['comp']}"; UN[f"C{cal+7}"].number_format = "0.000"
defname("pf_cal", f"Units!$C${cal+7}")

# ---------------- Val：P/E 估值 ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（美元）。結論用「現價 ÷ FY2028 EPS（模型與共識）」；10 年落後 P/E 規則值不適用（保留計算，不進結論）。跨公司規則：合理倍數＝10 年（FY2016–FY2025 年底）P/E 的分位，依循環位置：見頂年 25 分位、中段中位數、谷底 75 分位。NVIDIA 的 FY(t) 對照日曆年 t−1，循環位置用共用規則的 lag 包裝（tools/cycle_position.py classify_lag），見頂年度讀設備市場模型"
V["A2"] = "不適用的理由：歷史倍數是「會計年度年底價 ÷ 該年度（剛結束）GAAP 稀釋 EPS」＝落後（trailing）倍數；規則把它乘在 FY2028 EPS 上，得到的是約 2028-01 的價格（距 2026-10-22 約 1.27 年，未折現；折現值另列）。歷史倍數含高成長期的高估值（FY2023 因 EPS 低谷達 114x），規則值遠高於現價——見下方「What must be true」"
V.cell(4, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, 5, ["項目", "A", "B", "C", "說明"])
V.cell(6, 1, "現價（2026-11-20 收盤）"); V["B6"] = "=px"; V["B6"].number_format = "0.00"
V.cell(7, 1, "現價 ÷ FY2028 EPS（模型）")
V.cell(8, 1, "現價 ÷ FY2029 EPS（模型）")
V.cell(9, 1, "現價 ÷ 共識 FY2028 EPS")
V.cell(10, 1, "命題：現價約為「2027 年 EPS」的倍數（工作單：13.5x；2027 年＝FY2028）")
for j, s in enumerate(SC):
    c = "BCD"[j]
    V[f"{c}7"] = f"=px/PL!E{SUMR[(s, 'eps')]}"; V[f"{c}8"] = f"=px/PL!F{SUMR[(s, 'eps')]}"
    for rr in (7, 8): V[f"{c}{rr}"].number_format = "0.0"
V["B9"] = "=px/cons_eps28"; V["B9"].number_format = "0.0"; V["B10"] = "=th_mult"; V["B10"].number_format = "0.0"
V["E7"] = "FY2028 EPS 三情境幾乎相同（情境係數從 FY2029 才開始；差在 B、C 的 LPDDR 成本），故 A、B、C 的 FY2028 倍數相近"
V["E9"] = "共識 EPS 為新 non-GAAP 口徑（含 SBC），與本模型口徑近似（Q 頁檢查列）"

V.cell(12, 1, "2. 循環位置（共用規則的 lag 版）與規則倍數").font = BOLD
V.cell(13, 1, "規則：各情境見頂年度（日曆年）取自設備市場模型（Mkt 頁「見頂年度」：" + "、".join(f"{s_} {PEAK[s_]}" for s_ in SC) + "）；NVIDIA 的 FY(t) 對照日曆年 t−1：t−1 早於見頂年＝中段（中位數）、等於＝見頂（25 分位）、晚於＝谷底（75 分位）。擁有者 2026-10-23 核准：FY2028 在 A、B 為中段，C 為見頂。")
hdr(V, 14, ["情境", "設備市場見頂年度（CY）", "FY2028 對照 CY", "FY2028 判定", "FY2028 倍數", "FY2029 對照 CY", "FY2029 判定", "FY2029 倍數", "規則"])
for i, s in enumerate(SC, 15):
    V.cell(i, 1, s); V.cell(i, 2, f"=pk_{s}")
    V.cell(i, 3, "=2028-1")
    V.cell(i, 4, "=" + CP.excel_rule_lag("2028", f"pk_{s}"))
    V.cell(i, 5, f'=IF(D{i}="見頂",pe_peak,IF(D{i}="谷底",pe_trough,pe_mid))').number_format = "0.0"
    V.cell(i, 6, "=2029-1")
    V.cell(i, 7, "=" + CP.excel_rule_lag("2029", f"pk_{s}"))
    V.cell(i, 8, f'=IF(G{i}="見頂",pe_peak,IF(G{i}="谷底",pe_trough,pe_mid))').number_format = "0.0"
    V.cell(i, 9, "tools/cycle_position.py classify_lag（lag＝1）")
V.cell(19, 1, "對照欄（只作對照，不當主值）：以 NVIDIA 本模型營收路徑自己的見頂年判斷循環位置").font = BOLD
hdr(V, 20, ["情境", "營收見頂 FY（FY2027–FY2030 內）", "對照 CY", "FY2028 判定", "FY2028 倍數", "觀測期是否截尾", "說明"])
for i, s in enumerate(SC, 21):
    rr = f"PL!D{PB[s]['rev']}:G{PB[s]['rev']}"
    V.cell(i, 1, s)
    V.cell(i, 2, f"=INDEX({{2027,2028,2029,2030}},MATCH(MAX({rr}),{rr},0))")
    V.cell(i, 3, f"=B{i}-1")
    V.cell(i, 4, "=" + CP.excel_rule("(2028-1)", f"C{i}"))
    V.cell(i, 5, f'=IF(D{i}="見頂",pe_peak,IF(D{i}="谷底",pe_trough,pe_mid))').number_format = "0.0"
    V.cell(i, 6, f'=IF(B{i}=2030,"是：營收到觀測期末仍在增加，見頂年未知","否")')
    V.cell(i, 7, "FY(t) 對照 CY t−1；以本模型營收最大的會計年度為見頂" if s == "A" else "同上")
V.cell(25, 1, "3. 規則值隱含股價（美元）——不適用：落後倍數含高成長期溢價，保留計算但不進結論；規則值＝FY2028 EPS × 依循環位置的倍數").font = BOLD
hdr(V, 26, ["情境", "EPS 年度", "EPS", "倍數類型", "倍數", "隱含股價（不適用；約 FY2028 年底，未折現）", "相對現價", "折現到現在"])
vr = 27; VAL = {}
for j, s in enumerate(SC):
    for y, typ, nm in ((2028, f"E{15 + j}", "rule"), (2028, "pe_peak", "參考：25 分位"), (2028, "pe_mid", "參考：中位數"), (2028, "pe_trough", "參考：75 分位"),
                       (2029, f"H{15 + j}", "rule29")):
        col = FC[y]
        V.cell(vr, 1, s); V.cell(vr, 2, f"FY{y}"); V.cell(vr, 3, f"=PL!{col}{SUMR[(s, 'eps')]}").number_format = "0.00"
        V.cell(vr, 4, f'="規則值（不適用）："&D{15 + j}' if nm == "rule" else (f'="規則值（FY2029；不適用）："&G{15 + j}' if nm == "rule29" else nm))
        V.cell(vr, 5, f"={typ}").number_format = "0.0"
        V.cell(vr, 6, f"=C{vr}*E{vr}").number_format = "#,##0"; V.cell(vr, 7, f"=F{vr}/px-1").number_format = "0%"
        V.cell(vr, 8, f"=F{vr}/(1+r_disc)^(1.27+{y - 2028})").number_format = "#,##0"
        if nm in ("rule", "rule29"):
            for c in range(1, 9): V.cell(vr, c).fill = KEY
            VAL[(s, y)] = vr
        vr += 1
V.cell(vr, 1, "FY2029 折現年數＝1.27＋1（FY2029 年底約 2029-01）；折現率為 In 頁 r_disc（Assumed 8–12%）。").font = Font(italic=True)
vr += 2
V.cell(vr, 1, "4. What must be true：要讓 FY2028 年底價等於現價 ×（1＋報酬），需要的倍數（情境 A 的 FY2028 EPS）").font = BOLD; vr += 1
hdr(V, vr, ["FY2028 年底隱含價 ÷ 現價", "所需倍數", "對照：歷史 25 分位", "對照：歷史中位數", "對照：歷史 75 分位"]); vr += 1
WMT0 = vr
for x in (1.0, 1.1, 1.21, 1.5, 2.0):
    V.cell(vr, 1, x).font = BLUE; V.cell(vr, 1).number_format = "0.00"
    V.cell(vr, 2, f"=px*A{vr}/PL!E{SUMR[('A', 'eps')]}").number_format = "0.0"
    V.cell(vr, 3, "=pe_peak").number_format = "0.0"; V.cell(vr, 4, "=pe_mid").number_format = "0.0"; V.cell(vr, 5, "=pe_trough").number_format = "0.0"
    vr += 1
V.cell(vr, 1, "讀法：1.00＝價格不變、1.21＝兩年約 10% 年報酬。現價 ÷ FY2028 EPS 約 15x，遠低於歷史年底倍數的 25 分位；規則值反映的是 NVIDIA 過去的高成長溢價，不是它在 EPS 成長放緩時仍會被給的倍數。")
vr += 2
assert vr < 70, vr
# 十年倍數歷史與規則值（tools/valuation_rule.py）
PE_MT = [None, 42.09, 50.33, 21.47, 51.97, 74.74, 63.40, 114.67, 51.61, 40.78]   # Macrotrends Jan-31 P/E，FY2016–FY2025
PE_FR = [24.4, 34.93, 46.79, 23.55, 52.18, 72.17, 58.56, None, None, None]        # fullratio 日曆年年底 P/E（2016–2022；日期口徑不同，僅參考）
block_end = VR.add_rule_block(V, 70, [{"id": "P/E", "name": "P/E", "sources": [
    {"label": "Macrotrends（1 月 31 日 ÷ TTM GAAP EPS）", "vals": PE_MT, "tag": "Interested-party（資料商；搜尋摘要，頁面無法開啟）；FY2016 未找到；FY2017 取自另一摘要；FY2023 114.67（區間 112.19–114.67）；與 Wisesheets 對照：FY2019 20.29、FY2023 106.44、FY2024 51.63"},
    {"label": "fullratio（日曆年年底 P/E，僅參考）", "vals": PE_FR, "tag": "Interested-party（日期口徑為 12 月底而非會計年度年底；2016–2022 共 7 年；不採用）", "use": False}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2028 EPS（A）", "basis": f"=PL!E{SUMR[('A', 'eps')]}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2028 EPS（A）", "basis": f"=PL!E{SUMR[('A', 'eps')]}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2028 EPS（A）", "basis": f"=PL!E{SUMR[('A', 'eps')]}"}]}],
    "0.0", "規則（Andy 2026-10-13）：合理倍數＝2016–2025 年底 P/E 依循環位置取分位。本模型來源：只有 Macrotrends 一個序列可用（9 年，缺 FY2016）；第二個來源（fullratio）為日曆年年底口徑，只列參考。自算（會計年度年底收盤價 ÷ GAAP 稀釋 EPS）的收盤價在建置環境找不到（未找到），見 Sources 頁待補。")
rule_rows = [rw for rw in range(70, block_end) if str(V.cell(rw, 1).value or "").startswith("規則值：")]
assert len(rule_rows) == 3, rule_rows
for nm, rw in zip(("pe_peak", "pe_mid", "pe_trough"), rule_rows):
    defname(nm, f"Val!$C${rw}")
V.cell(block_end + 1, 1, "自算 P/E 的缺口：會計年度年底收盤價（FY2016–FY2025）未找到；已找到公司 GAAP 稀釋 EPS（as reported／分割調整：見下表），待補收盤價後可自算第二來源").font = BOLD
hdr(V, block_end + 2, ["會計年度", "GAAP 稀釋 EPS（原報）", "分割除數", "分割調整後 EPS", "non-GAAP EPS（調整後）", "來源"])
EPSH = [("FY2016", 1.08, 40, 1.67), ("FY2017", 2.57, 40, 3.06), ("FY2018", 4.82, 40, 4.92), ("FY2019", 6.63, 40, 6.64), ("FY2020", 4.52, 40, 5.79),
        ("FY2021", 1.73, 10, 2.50), ("FY2022", 3.85, 10, 4.44), ("FY2023", 1.74, 10, 3.34), ("FY2024", 11.93, 10, 12.96), ("FY2025", 2.94, 1, 2.99)]
for i, (fy_, e, dv, ng) in enumerate(EPSH):
    rw = block_end + 3 + i
    V.cell(rw, 1, fy_); V.cell(rw, 2, e).font = BLUE; V.cell(rw, 3, dv).font = BLUE
    V.cell(rw, 4, f"=B{rw}/C{rw}"); V.cell(rw, 5, f"={ng}/C{rw}")
    V.cell(rw, 6, "NVIDIA 第四季新聞稿（nvidianews.nvidia.com）；FY2016–FY2020 原報為 4:1 與 10:1 分割前（除數 40）；FY2021–FY2024 原報已含 4:1、未含 10:1（除數 10）；FY2025 已含兩次分割（除數 1）。non-GAAP 為舊口徑（排除 SBC）。FY2016 取自搜尋摘要")
    for c in "BDE": V[f"{c}{rw}"].number_format = "0.000"
V.column_dimensions["A"].width = 52
for c in "BCDEFGHIJ": V.column_dimensions[c].width = 18
V.column_dimensions["K"].width = 60

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A，k_rec 校準後的基準）：對 FY2028、FY2029、FY2030 的營收、EPS 與隱含股價（規則值，不適用，僅供對照）的影響。每個案例是一個完整的推導區塊（本頁下方，與 PL 同一引擎）。隱含股價＝EPS × 情境 A 的規則倍數（FY2028：Val!E15；FY2029：Val!H15）"
hdr(SE, 3, ["案例", "設定", "FY2028 營收", "FY2028 EPS", "FY2028 EPS 相對基準", "FY2028 隱含價（規則值，不適用，僅供對照）", "隱含價相對基準", "FY2029 營收", "FY2029 EPS", "FY2029 EPS 相對基準", "FY2029 隱含價（規則值，不適用）", "隱含價相對基準", "FY2030 EPS", "FY2030 EPS 年增（對 FY2029）"])
sh_nv = lambda cy: f"((Units!{cyc(cy)}{SHR['A'][('ds', 'nv')]}+{{d}})/Units!{cyc(cy)}{SHR['A'][('ds', 'nv')]})"
PFCASE = "對照：v0.1 的作法——只調售價（pf_cal；k_rec＝1）"
cases = [("NVIDIA 顆數係數 低（×0.9）", "FY2028 起所有 NVIDIA 世代顆數 ×0.9", dict(uf="uk_lo")),
         ("NVIDIA 顆數係數 高（×1.1）", "×1.1", dict(uf="uk_hi")),
         ("Rubin Ultra 售價 低", "GPU 模組價 60K", dict(pm_ru="pm_ru_lo")), ("Rubin Ultra 售價 高", "GPU 模組價 100K", dict(pm_ru="pm_ru_hi")),
         ("ASIC 金額份額 +5pt（NVIDIA 份額 −5pt）", "NVIDIA 顆數 ×(份額−5pt)÷份額（Units 頁金額份額），總市場金額不變", dict(nvm=lambda cy: sh_nv(cy).format(d="-dsh"))),
         ("ASIC 金額份額 −5pt（NVIDIA 份額 +5pt）", "NVIDIA 顆數 ×(份額+5pt)÷份額", dict(nvm=lambda cy: sh_nv(cy).format(d="dsh"))),
         ("HBM／LPDDR 吸收比例 0（全額轉嫁）", "吸收比例 0.0", dict(abs="abs_mem_lo")), ("HBM／LPDDR 吸收比例 1（全額吸收）", "吸收比例 1.0", dict(abs="abs_mem_hi")),
         ("中國恢復 低（10）", "FY2028 起每年加 10", dict(cn="cn_amt_lo")), ("中國恢復 基準（20）", "每年加 20", dict(cn="cn_amt")), ("中國恢復 高（40）", "每年加 40", dict(cn="cn_amt_hi")),
         ("營業費用率 −2pt", "營業費用額外 −2% × 營收", dict(opxa="opx_adj_lo")), ("營業費用率 +2pt", "+2% × 營收", dict(opxa="opx_adj_hi")),
         ("CY2029 顆數與 CY2028 持平（FY2030 顆數持平）", "核心問題：顆數持平以後 EPS 還能不能成長；網通同步持平", dict(flat29=True)),
         (PFCASE, "全部運算售價（與非 HBM 成本）× pf_cal，顆數不縮放：讓 FY2027 的 Data Center 等於錨點；FY2028 毛利率與公司指引不一致（見 Recon 對應列）；不進基準", dict(pf="pf_cal", krec="1", cnh="c_nh_p"))]
SE.cell(4, 1, "基準（情境 A）"); SE.cell(4, 2, "PL 區塊 A")
base_row = 40
SB = {}
for n, (nm, setting, ov) in enumerate(cases):
    r0_ = base_row
    SB[nm] = engine(SE, base_row, f"案例區塊：{nm}（情境 A）", scn="A", **ov)
    base_row = SB[nm]["end"] + 2
def put_case(i, name, setting, R, pre):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    SE[f"C{i}"] = f"={pre}E{R['rev']}"; SE[f"D{i}"] = f"={pre}E{R['eps']}"; SE[f"H{i}"] = f"={pre}F{R['rev']}"; SE[f"I{i}"] = f"={pre}F{R['eps']}"
    SE[f"M{i}"] = f"={pre}G{R['eps']}"; SE[f"N{i}"] = f"=M{i}/I{i}-1"; SE[f"M{i}"].number_format = "0.00"; SE[f"N{i}"].number_format = "0.0%"
    SE[f"F{i}"] = f"=D{i}*Val!$E$15"; SE[f"K{i}"] = f"=I{i}*Val!$H$15"
    SE[f"E{i}"] = f"=D{i}/D$4-1"; SE[f"G{i}"] = f"=F{i}/F$4-1"; SE[f"J{i}"] = f"=I{i}/I$4-1"; SE[f"L{i}"] = f"=K{i}/K$4-1"
    for c in "CH": SE[f"{c}{i}"].number_format = "#,##0.0"
    for c in "DI": SE[f"{c}{i}"].number_format = "0.00"
    for c in "FK": SE[f"{c}{i}"].number_format = "#,##0"
    for c in "EGJL": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 A）", "PL 區塊 A", PB["A"], "PL!")
for n, (nm, setting, ov) in enumerate(cases):
    put_case(5 + n, nm, setting, SB[nm], "")
nn = 5 + len(cases)
put_case(nn, "顆數情境 B", "CY2028 ×0.8、CY2029 ×0.85；記憶體 B 路徑", PB["B"], "PL!")
put_case(nn + 1, "顆數情境 C", "CY2028–29 ×0.6；記憶體 C 路徑", PB["C"], "PL!")
put_case(nn + 2, "對照：v0.1 基準（k_rec＝1，未校準）", "FY2027 由下而上高於錨點；FY2028 起沿用未校準水準", PB0, "PL!")
SE.cell(nn + 4, 1, "讀法：FY2028（≈CY2027）三情境幾乎相同；顆數係數、售價與吸收比例的影響從 FY2028 起；情境 B、C 的差異從 FY2029 起。隱含價欄為規則值（10 年落後 P/E 分位，不適用，僅供對照），只反映 EPS 變動，不反映循環位置變動。")
SENS_N = len(cases)
SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 56
for c in "CDEFGHIJKLMN": SE.column_dimensions[c].width = 15

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 公司指引、共識、市場層。只作事後對照，不為對上數字而調整參數。公司指引（FY2028 營收年增約 70%、毛利率 72–73%）與共識只放在這裡，不用於校準"
hdr(RC, 3, ["項目", "對照值", "模型 A", "差距 A", "模型 B", "差距 B", "模型 C", "差距 C", "對照來源", "說明"])
rr_ = 4
RFMT = {}
def rec(label, ref, getter, src, note="", fmt="#,##0.0", pt=False, fmts=None):
    global rr_
    RFMT[rr_] = (fmt, ref is not None)
    RC.cell(rr_, 1, label)
    if ref is not None: RC.cell(rr_, 2, ref).number_format = fmt
    for j, s in enumerate(SC):
        cv, cd = 3 + 2 * j, 4 + 2 * j
        RC.cell(rr_, cv, getter(s)).number_format = fmt
        if ref is not None:
            L = chr(64 + cv)
            RC.cell(rr_, cd, f"={L}{rr_}-B{rr_}" if pt else f"={L}{rr_}/B{rr_}-1").number_format = "0.0%"
    RC.cell(rr_, 9, src); RC.cell(rr_, 10, note); rr_ += 1
pl = lambda key, y: (lambda s: f"=PL!{FC[y]}{SUMR[(s, key)]}")
RC.cell(rr_, 1, "A. FY2028 vs 公司指引與共識（校準時未使用）").font = BOLD; rr_ += 1
rec("FY2028 營收 vs 指引推算（FY2027 錨點 ×(1＋75%)）", "=a27_rev*(1+g28_gr)", pl("rev", 2028), "公司 Q3 FY27 法說逐字稿；美元金額：公司沒有直接陳述", "本列用錨點 × 1.75 推算")
rec("FY2028 營收年增 vs 指引 75%（差距以百分點計）", "=g28_gr", pl("g", 2028), "同上", "", fmt="0.0%", pt=True)
rec("FY2028 營收 vs 共識推算（共識 FY2027 營收 ×(1＋63%)）", "=cons_rev27*(1+cons_g28)", pl("rev", 2028), "stockanalysis／Yahoo（二手）", "共識 FY2028 營收直接值：未找到")
rec("FY2028 毛利率 vs 指引 72–73% 中點（百分點）", "=g28_gm", pl("gm", 2028), "二手報導；逐字稿未取得", "", fmt="0.0%", pt=True)
rec("FY2027 錨點 EPS vs 共識 FY2027 EPS", "=cons_eps27", pl("eps", 2027), "stockanalysis（二手）", "")
rec("FY2028 EPS vs 共識 FY2028 EPS", "=cons_eps28", pl("eps", 2028), "stockanalysis（二手；2026-12-21）", "分析師區間 13.13–19.65（In 頁；10 月）", fmt="0.00")
rec("FY2028 毛利率：v0.1 對照案例（只調售價 pf_cal）vs 指引 72–73% 中點（百分點）", "=g28_gm", lambda s: f"=Sens!E{SB[PFCASE]['gm']}", "Sens 對照案例（只調售價，顆數不縮放）", "與公司指引不一致：只調售價時 HBM 成本相對營收被放大，FY2028 毛利率偏低", fmt="0.0%", pt=True)
rec("FY2029 EPS（共識：未找到）", None, pl("eps", 2029), "—", "WallStreetSmart 自有模型 FY2029 EPS 20.70（非共識，不採）", fmt="0.00")
RC.cell(rr_, 1, "B. FY2027 水準差與 k_rec（v0.1.1：基準已用 k_rec 校準到錨點；未校準的差額保留供查）").font = BOLD; rr_ += 1
ABU = PB["A"]; ZBU = PB0
rec("Data Center 營收：未校準由下而上（k_rec＝1；運算＋網通）vs 公司錨點", "=a27_dc", lambda s: f"=PL!D{ZBU['comp']}+PL!D{ZBU['net']}", "公司 Q1～Q3 實績＋Q4 指引（v0.1 基準的差額）", "FY2027 三情境相同（情境係數從 CY2028 起）")
rec("認列顆數係數 k_rec（Derived）", None, lambda s: "=k_rec", "錨點 Data Center ÷ 未校準由下而上", "以已發生的實績校準，只用於 FY2027（v0.4 起 FY2028 改用 k_f28、FY2029 起 k_f29／k_f29bc）；營收與成本同比例縮放；顆數層與售價層無法分開識別", fmt="0.000")
rec("認列後 FY2027 Data Center 營收 vs 錨點（應為 0）", "=a27_dc", lambda s: f"=PL!D{ABU['comp']}+PL!D{ABU['net']}", "校準恆等式，非獨立檢驗", "")
rec("認列後 FY2027 毛利率 vs 錨點毛利率（應為 0；百分點）", "=a27_gp/a27_rev", lambda s: f"=PL!D{ABU['bugm']}", "c_nh 校準恆等式，非獨立檢驗", "", fmt="0.0%", pt=True)
rec("認列顆數（百萬顆）：k_rec × 市場層 vs 市場層 CY2026 NVIDIA 顆數", "=u_bw_26+u_rb_26+u_ru_26+u_hp_26", lambda s: f"=PL!D{ABU['nvu']}", "市場層 UNITS（markets/memory，未修改）", "認列顆數低於市場層＝顆數層與售價層的合併下調", fmt="0.00")
rec("  網通：本模型歸屬（未縮放）vs 實際推估 rep_nv26（markets/network 的對帳）", "=rep_nv26", lambda s: f"=PL!D{ZBU['net']}", "markets/network v0.2.2 Recon：−16.6%", "歸屬比例為 Assumed")
rec("  網通：本模型歸屬（未縮放）vs Q1 FY27 實際年化（14.8 × 4）", "=net_q1*4", lambda s: f"=PL!D{ZBU['net']}", "公司 Q1 FY27 稿", "網通季增中，年化為下限")
rec("  運算：未校準由下而上 vs 錨點 Data Center − 網通推估（rep_nv26）", "=a27_dc-rep_nv26", lambda s: f"=PL!D{ZBU['comp']}", "網通推估 rep_nv26＝74（Q1 實際 14.8＋推估）", "把網通拿掉後的運算差距（B2 節各候選來源以此為缺口）")
RC.cell(rr_, 1, "B2. 差額來源待查（以上一列的運算缺口為準；各列為候選來源，未驗證）").font = BOLD; rr_ += 1
hdr(RC, rr_, ["候選來源", "對照值", "模型 A", "差距 A", "模型 B", "差距 B", "模型 C", "差距 C", "目前狀態", "可查的公開資料"]); rr_ += 1
GAP = lambda: f"(PL!D{ZBU['comp']}-(a27_dc-rep_nv26))"
rec("① Rubin CY2026 出貨時點（FY↔CY）：缺口相當於 Rubin 顆數（百萬）；對照值＝Rubin CY2026 顆數", "=u_rb_26", lambda s: f"={GAP()}/PL!D{ZBU['px_rb']}",
    "未驗證。二手報導：Rubin 量產出貨自日曆年 2026 第三季開始、第四季放量（digitalcitizen、winbuzzer、經濟日報經 wccftech）；日曆年第三季多數落在 FY2027 第二、三季，只有 2027 年 1 月落在 FY2027 之外，時點本身應只解釋小部分缺口（本模型推論，未驗證）",
    "可查：公司法說與 10-Q 的 Rubin 營收認列時點與出貨顆數（財務長書面說明、10-Q 本環境無法開啟）；TrendForce 的 Rubin 季別出貨；ODM（鴻海、廣達）月營收與機櫃出貨", fmt="0.00")
rec("① 同上：缺口占 Rubin CY2026 顆數的比例（需落在 FY2027 之外的比例）", None, lambda s: f"={GAP()}/PL!D{ZBU['px_rb']}/u_rb_26", "—", "比例愈高，愈難只用出貨時點解釋", fmt="0.0%")
rec("② B200／B300 價差：僅靠 Blackwell 均價下調解釋缺口，所需降幅", None, lambda s: f"={GAP()}/PL!D{ZBU['r_bw']}",
    "未驗證。公司不分 B200／B300 揭露；橋接表 Rack 頁只有 GB300（模組價 40.4K）。二手：HSBC 稱 B200→B300（GB200→GB300）沒有明顯 ASP 提升（wccftech 轉述，原報告未取得）→ 價差本身不足以解釋缺口",
    "可查：賣方 ASP 估計（HSBC、KeyBanc）、B200 HGX 8 卡系統報價（經銷商）、GB200 機架價與 GB300 機架價對照；目前只找到機架層級 $3.7–4.0M（blog，無原始出處）", fmt="0.0%")
rec("③ 匣級加價保留比例 k_tray 由基準降到 0：未校準運算營收變動占缺口的比例", None, lambda s: f"=k_tray*(u_bw_26*pres_bw+u_rb_26*pres_rb+u_ru_26*pres_ru+u_hp_26*pres_hp)/{GAP()}",
    "Assumed（0–1）。公司不揭露匣級加價與 ODM 分成", "可查：NVIDIA 與 ODM（鴻海、廣達、緯創）的毛利率與營收認列方式（是否以機櫃或 GPU 板認列）", fmt="0.0%")
rec("④ 顆數層（市場層 UNITS 為賣方與研調估計）：全歸顆數層時，CY2026 NVIDIA 顆數需為（百萬顆）；對照值＝市場層", "=u_bw_26+u_rb_26+u_ru_26+u_hp_26", lambda s: f"=(a27_dc-rep_nv26)/(PL!D{ZBU['comp']}/PL!D{ZBU['nvu']})",
    "未驗證。市場層顆數為 Morgan Stanley、TrendForce 等估計（Interested-party）", "可查：台積電 CoWoS 出貨與 NVIDIA 分配、各研調的 2026 出貨更新；公司不揭露顆數", fmt="0.00")
rec("⑤ 全歸售價層時，每顆平均運算售價（US$K）；對照值＝模型（未校準）", f"=PL!D{ZBU['comp']}/PL!D{ZBU['nvu']}", lambda s: f"=(a27_dc-rep_nv26)/PL!D{ZBU['nvu']}", "未驗證", "同②③", fmt="0.0")
RC.cell(rr_, 1, "C. 網通與記憶體").font = BOLD; rr_ += 1
rec("HBM 價格指數 CY2027 ÷ CY2026：本模型（markets/memory）vs 橋接表 VR200 2027 合約（36 ÷ 16.7）", f"={BR['hbm_px'][3]}/{BR['hbm_px'][1]}", lambda s: f"=hbm_{s}_27/hbm_{s}_26", "橋接表 Rack 頁 D4／C4（Tokenomics v20.1）", "市場層混合價 +80%；橋接表 HBM4 合約 +116%：吸收時毛利率壓力的上限", fmt="0.00")
rec("HBM 價格 CY2027 ($/GB)：市場層 vs 二手 HBM4 估計（Bernstein 約 $53、Fubon $31–32、TrendForce 約 $36）", 36, lambda s: f"=hbm_{s}_27", "Silicon Analysts／TrendForce／Bernstein（二手；賣方與記憶體廠有價格方向誘因）", "市場層為混合單價（含 HBM3E）", fmt="0.0")
RC.cell(rr_, 1, "D. 命題檢查（不為對上而調參數）").font = BOLD; rr_ += 1
rec("2027 年 NVIDIA 金額份額（加速器晶片，模組層級）vs 命題下緣 75%", "=th_sh_lo", lambda s: f"=Units!{cyc(2027)}{SHR[s][('ds', 'nv')]}", "擁有者命題；外部來源：未找到", "區間見 Sens（ASIC 單價 Assumed）；命題上緣 80%", fmt="0.0%", pt=True)
rec("2027 年 NVIDIA 金額份額 vs 命題上緣 80%", "=th_sh_hi", lambda s: f"=Units!{cyc(2027)}{SHR[s][('ds', 'nv')]}", "同上", "", fmt="0.0%", pt=True)
rec("2027 年 NVIDIA 顆數份額（對照 DIGITIMES：約 35% 的 2027 顆數）", 0.351, lambda s: f"=Units!{cyc(2027)}{SHR[s][('us', 'nv')]}", "DIGITIMES Research 2026-10-13（二手）", "顆數份額與金額份額差距大＝NVIDIA 單價遠高於 ASIC", fmt="0.0%", pt=True)
rec("FY2028 毛利率 − FY2027 毛利率（百分點；命題：HBM 漲價壓毛利 2–3 個百分點）", -0.025, lambda s: f"=PL!E{SUMR[(s, 'gm')]}-PL!D{SUMR[(s, 'gm')]}", "擁有者命題（中點 −2.5pt）", "含吸收比例、世代組合與 Rubin 較高售價；HBM 成本占營收的變化見下一列", fmt="0.0%", pt=True)
rec("HBM 成本占由下而上營收：FY2028 − FY2027（百分點，吸收前）", None, lambda s: f"=PL!E{PB[s]['hbmr']}-PL!D{PB[s]['hbmr']}", "—", "吸收比例 0.5 時約一半轉嫁到售價", fmt="0.0%")
rec("現價 ÷ FY2028 EPS vs 命題 13.5x", "=th_mult", lambda s: f"=px/PL!E{SUMR[(s, 'eps')]}", "擁有者命題；共識 EPS 下約 13.4x", "EPS 越高，現價越便宜", fmt="0.0")
RC.cell(rr_, 1, "E. 預留").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "R4 產業部署路徑（markets/deploy_path/，尚未建立）：上線後以 NVIDIA 資料中心營收 ÷ 部署 GW 對照 IT capex"); RC.cell(rr_, 10, "預留列：本版無數值"); rr_ += 1
RC.column_dimensions["A"].width = 78
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 46; RC.column_dimensions["J"].width = 90

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司原文＝NVIDIA 8-K 新聞稿，已逐頁抓取；CFO 書面說明、10-Q、法說逐字稿在建置環境無法開啟，其內容只經搜尋摘要）"; SO["A1"].font = BOLD
srcs = [("公司：Q2 FY27 新聞稿（2026-08-26）", PR + "second-quarter-fiscal-2027"), ("公司：Q1 FY27 新聞稿（2026-05-20）", PR + "first-quarter-fiscal-2027"),
        ("公司：Q3 FY27 新聞稿（2026-11-17；外部稽核優化 W3-4 滾入）", PR + "third-quarter-fiscal-2027"), ("公司：Q3 FY27 CFO Commentary", "https://s201.q4cdn.com/141608511/files/doc_financials/2027/Q327/Q3FY27-CFO-Commentary.pdf"), ("公司：Q4 FY26 新聞稿", PR + "fourth-quarter-and-fiscal-2026"), ("公司：Q3 FY26 新聞稿", PR + "third-quarter-fiscal-2026"),
        ("公司：Q2 FY26 新聞稿", PR + "second-quarter-fiscal-2026"), ("公司：Q1 FY26 新聞稿", PR + "first-quarter-fiscal-2026"),
        ("公司：Q4 FY25 新聞稿（FY2025 全年；EPS 歷史）", PR + "fourth-quarter-and-fiscal-2025"),
        ("公司：FY2016–FY2024 第四季新聞稿（EPS 歷史）", "https://nvidianews.nvidia.com/news/nvidia-announces-financial-results-for-fourth-quarter-and-fiscal-2024 等"),
        ("公司：Q1 FY27 CFO 書面說明（網通 14.8 之外的拆分；無法開啟：未找到）", "https://s201.q4cdn.com/141608511/files/doc_financials/2027/Q127/Q1FY27-CFO-Commentary.pdf"),
        ("二手：Q2 FY27 法說摘要（FY2028 營收約 +75%、毛利率路徑）", "https://finance.yahoo.com/technology/ai/articles/nvidia-q2-earnings-call-highlights-230417656.html"),
        ("二手：CNBC（70% 成長）", "https://www.cnbc.com/2026/08/26/nvidia-70percent-growth-forecast-puts-it-on-track-to-be-tech-no-2-company.html"),
        ("二手：implicator.ai（毛利率路徑 Q4 FY27 71–72%、FY2028 72–73%）", "https://www.implicator.ai/nvidia-70-percent-growth-forecast-margin-outlook/"),
        ("二手：Webull（Q3 指引 108B）", "https://www.webull.com/blog/304-Nvidia-Q2-FY2027-Earnings-Beats-Revenue-EPS-Estimates-Guides-Q3-to-108B"),
        ("二手：247wallst（共識 FY2028 EPS 15.70–15.91）", "https://247wallst.com/investing/2026/10/19/nvidia-stock-could-be-headed-for-a-significant-revaluation/"),
        ("二手：Wallstreetzen（FY2028 EPS 平均 16.13）", "https://www.wallstreetzen.com/stocks/us/nasdaq/nvda/stock-forecast"),
        ("二手：stockanalysis（共識 FY2027、現價、遠期 P/E）", "https://stockanalysis.com/stocks/nvda/forecast/"),
        ("二手：Macrotrends（會計年度年底 P/E）", "https://www.macrotrends.net/stocks/charts/NVDA/nvidia/pe-ratio"),
        ("二手：Wisesheets（P/E 對照）", "https://www.wisesheets.io/pe-ratio/NVDA"), ("二手：fullratio（日曆年年底 P/E）", "https://fullratio.com"),
        ("二手：HSBC MI355X $23K（finviz）", "https://finviz.com/news/165555/hsbc-trims-amd-target-amid-revised-pricing-assumptions"),
        ("二手：BofA Rubin Ultra 機架約 $21M（wccftech）", "https://wccftech.com/nvidia-rubin-ultra-rack-estimated-to-cost-21-million-hbm4e-swelling-to-1-5m-per-unit/"),
        ("二手：Bernstein VR200 $9.1M、HBM4 $53/GB（wccftech）", "https://wccftech.com/bernstein-warns-nvidias-vera-rubin-racks-will-hit-9-1-million-as-hbm4-prices-triple-to-53-per-gigabyte/"),
        ("二手：TrendForce／Silicon Analysts（HBM4 堆疊 $600→$1,300）", "https://siliconanalysts.com/market/trendforce-lifts-2027-hbm-asp-forecast-to-121-hbm4-stack-seen-doubling-to-1-300-2026-10-01"),
        ("二手：DIGITIMES（2027 ASIC 15.26M 顆 vs NVIDIA 約 9.1M）", "https://www.digitimes.com/reports/item.php?id=20261013RS400"),
        ("二手：Kaiso（2028 前 NVIDIA 份額 60–75%）", "https://www.kaisoresearch.com/blog/ai-accelerators-market-431b-by"),
        ("市場層：markets/memory/market.py（UNITS）；tsmc、skhynix、markets/network、markets/chip_bridge、markets/equipment 成品（本 repo）", ""),
        ("待補（人工）：FY2016–FY2025 會計年度年底收盤價（Yahoo／Nasdaq 歷史價）；CFO 書面說明；Q2 FY27 法說逐字稿", "未找到"),
        ("SemiAnalysis", "未單獨使用（僅作為 Ironwood 租用價的二手出處，未採）")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 80; SO.column_dimensions["B"].width = 140

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("NVIDIA（NVDA）收支與估值模型 v0.2.1（AI 半導體 Project：運算層第一個樣板）　2026-10-25", True),
 ("v0.1.1（PR 審查後）：(1) 新增 NVIDIA 認列顆數係數 k_rec（Derived，只在本模型內縮放，不改 markets/memory 的共用顆數；營收與成本同比例縮放），使 FY2027 由下而上的 Data Center 營收與毛利率等於錨點，FY2028 起沿用；v0.1 的未校準基準保留在 PL 對照區塊與 Sens。(2) 原 pf_cal（只調售價）留在 Sens 當對照。(3) Recon 新增 B2「差額來源待查」。(4) Val：10 年落後 P/E 規則值標「不適用」（保留計算，不進結論）。", False),
 ("模型命題：NVIDIA 的營收＝加速器顆數 × 每顆售價＋網通附掛。2027 年 ASIC 把 NVIDIA 的金額份額壓到約 75–80%，HBM 漲價壓毛利 2–3 個百分點。股價取決於 2028 年顆數持平之後，EPS 還能不能成長：現價約為 2027 年 EPS 的 13.5 倍，是低估，還是見頂前的折價。", False),
 ("核心問題：加速器顆數在 2028 年持平以後，NVIDIA 的 EPS 還能不能成長。（命題的「2027 年」＝日曆年 2027＝FY2028；「2028 年顆數持平」＝CY2028＝FY2029，故問題是 FY2030 EPS 相對 FY2029。）", False), ("", False),
 ("會計年度：FY(t)＝t−1 年 2 月～t 年 1 月，約等於日曆年 t−1（FY2027＝CY2026 … FY2030＝CY2029）。上游市場層是日曆年，FY(t) 直接取 CY(t−1)，不做跨年加權（11/12 落在同一日曆年）——這是近似。預測期 FY2027–FY2030。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("各世代顆數（markets/memory UNITS × 情境係數）× 每顆售價（橋接表 Rack 頁：GPU 模組＋CPU＋LPDDR＋匣級加價中 NVIDIA 保留的部分；Rubin Ultra 為 Assumed 區間）→ 運算營收；＋網通附掛（markets/network 的「NVIDIA 網通（本模型歸屬）」列，B／C 依顆數係數縮放）＋Edge Computing（公司實績＋成長率）", False),
 ("毛利率：非 HBM 成本占基準售價的比例（c_nh）在 FY2027 校準到公司錨點毛利率；FY2028 起毛利率的變化來自 HBM 與 LPDDR 成本（markets/memory 的情境別價格路徑 × 每顆容量）、NVIDIA 吸收比例（In 頁 abs_mem，Assumed 0–1，基準 0.5）、世代與顆數組合。中國資料中心運算基準為 0（公司 Q3 FY27 指引假設），Sens 列恢復。", False),
 ("EPS 口徑：GAAP 扣除權益證券損益（一次性），含股票薪酬；近似公司自 Q1 FY27 起的新 non-GAAP（含 SBC；Q 頁檢查列差 −0.03～−0.02）。營業費用、稅率、股數：公司實績（Q 頁）＋In 頁假設。", False),
 ("校準：FY2027 ＝ Q1～Q3 實績＋Q4 公司指引（$130.0B ±3%，含多一週）。k_rec（Derived）＝錨點 Data Center 營收 ÷ 未校準的由下而上（市場層顆數 × 橋接表售價＋網通歸屬）；以已發生的實績校準，不用公司對 FY2028 的預測；顆數層與售價層無法分開識別，k_rec 是合併係數，只用於 FY2027；v0.4 起 FY2028 用 k_f28（1.0）、FY2029 起情境 A 用 k_f29（0.9）、情境 B 與 C 用 k_f29bc（1.0），依據見 In 頁。c_nh 另讓 FY2027 毛利率等於錨點毛利率。驅動因子從 FY2028 起作用。公司指引（FY2028 營收約 +75%、毛利率 72–73%）與共識只在 Recon 對帳，不作校準。", False),
 ("估值：P/E 規則——FY2016–FY2025 年底 P/E 分位（見頂 25 分位、中段中位數、谷底 75 分位）；循環位置用 tools/cycle_position.py 的共用規則（lag 版：FY(t) 對照 CY t−1；見頂年度讀設備市場模型 " + "、".join(f"{s_} {PEAK[s_]}" for s_ in SC) + " → FY2028：" + "、".join(f"{s_} {CP.classify_lag(2028, PEAK[s_])}" for s_ in SC) + "）；另列以本模型營收路徑自己的見頂年判斷的對照欄（只作對照）。10 年落後 P/E 規則值標「不適用」（歷史倍數含高成長期溢價；保留計算，不進結論）；結論用現價 ÷ FY2028 EPS（模型與共識）。前瞻 P/E 歷史資料由擁有者另行提供，本版不做。", False), ("", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未單獨使用。公司原文＝8-K 新聞稿（nvidianews.nvidia.com，已抓取）；CFO 書面說明、10-Q、法說逐字稿無法開啟，相關數字只經搜尋摘要（標二手），原文待人工複核。", False),
 ("已知限制：(1) k_rec 是顆數層與售價層的合併係數（無法分開識別，Recon B2 列各候選來源與公開資料，皆未驗證）；v0.4 起不再假設該缺口全額持續（FY2028 消失；FY2029 起只有情境 A 保留一半，Assumed）；Sens 對照案例顯示 v0.1 未校準基準與只調售價（pf_cal）的結果，後者 FY2028 毛利率與公司指引不一致。(2) 吸收比例、Rubin Ultra 售價、ASIC 單價、Edge 與網通毛利率為 Assumed。(3) P/E 歷史只有一個可用序列（Macrotrends，9 年）；自算需要會計年度年底收盤價（未找到）。(4) 10 年落後 P/E 規則值不適用：歷史倍數含高成長期溢價，乘在 FY2028 EPS 上得到的價格遠高於現價（Val 頁 What must be true）。(5) FY↔CY 近似：Rubin 在 CY2026 的 1.7M 顆多數出貨在 FY2027 Q4 之後。(6) 網通的 B／C 縮放假設組合不變。(7) 公司 FY2028 美元指引（約 $690B）未找到直接陳述。", False)]
lines.append(("v0.1.2（2026-10-25）：Val 頁新增「0. 目標價與上檔空間」（放在 Val 既有內容之後，不位移既有儲存格）與 In 頁目標價情境權重 tp_wA／tp_wB／tp_wC（0.3／0.5／0.2，Assumed）。主估值法標「不適用」，目標價改用十年 P/E 中位數 × 各情境 FY2027 EPS；其餘儲存格不變。", False))
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

# ---------------- 舊法：規則值情境加權（v0.1.2 的「0. 目標價與上檔空間」；v0.2 改名保留，不再叫目標價） ----------------
def add_target_price(V, imp, note, fmt, method, px_note):
    t0 = V.max_row + 2
    V.cell(t0, 1, "舊法：規則值情境加權（參考）").font = BOLD
    hdr(V, t0 + 1, ["項目", "數值", "", "", "說明"])
    V.cell(t0 + 2, 1, "規則值情境加權價（參考，非目標價）"); V[f"B{t0 + 2}"] = f"=tp_wA*B{t0 + 4}+tp_wB*B{t0 + 5}+tp_wC*B{t0 + 6}"; V[f"B{t0 + 2}"].number_format = fmt
    V[f"E{t0 + 2}"] = "權重 × 各情境隱含價"
    V.cell(t0 + 3, 1, "相對現價（參考）"); V[f"B{t0 + 3}"] = f"=B{t0 + 2}/px-1"; V[f"B{t0 + 3}"].number_format = "0.0%"; V[f"E{t0 + 3}"] = px_note
    for i, (s, lab) in enumerate((("A", "情境 A 隱含價（樂觀）"), ("B", "情境 B 隱含價（基準）"), ("C", "情境 C 隱含價（下檔）"))):
        rr = t0 + 4 + i
        V.cell(rr, 1, lab); V[f"B{rr}"] = imp[s]; V[f"B{rr}"].number_format = fmt; V[f"E{rr}"] = note[s]
    rr = t0 + 7
    V.cell(rr, 1, "情境權重 A／B／C"); V[f"B{rr}"] = "=tp_wA"; V[f"C{rr}"] = "=tp_wB"; V[f"D{rr}"] = "=tp_wC"
    for c in "BCD": V[f"{c}{rr}"].number_format = "0%"
    V[f"E{rr}"] = f'="合計 "&TEXT(B{rr}+C{rr}+D{rr},"0%")&"；In 頁 tp_wA／tp_wB／tp_wC（Assumed，Andy 可改）"'
    V.cell(t0 + 8, 1, "舊法說明"); V[f"B{t0 + 8}"] = method
    return t0
TP0 = add_target_price(V, {s: f"=pe_mid*PL!D{SUMR[(s, 'eps')]}" for s in SC},
    {s: f"情境 {s} FY2027 EPS（PL 頁）× 十年 P/E 中位數（第 6 節 pe_mid）" for s in SC}, "#,##0.00",
    "P/E：十年（FY2016–FY2025 會計年度年底，Macrotrends 9 年）落後 P/E 中位數 × 各情境 FY2027 EPS（不含權益證券損益；FY2027＝2026-02～2027-01）。"
    "本模型主估值法（FY2028 EPS × 循環位置分位）標「不適用」，依工作單改用此備案。十年倍數含高成長期溢價（FY2023 約 115x、FY2021 約 75x），偏誤方向為高估；"
    "FY2027 三情境 EPS 相同（情境差從 FY2028 起），故三情境隱含價相同；隱含價約為 FY2027 年底（2027-01）的價格、未折現。",
    "現價＝In 頁 px（2026-11-20 收盤）")

# ---------------- v0.2：三情境延伸到 FY2032、Val 第 0 節（DCF 與 Comparable 加權）、Sens 目標價參數 ----------------
XH, XR, XC = TP.extend_pl(PL, PB, FC, FYS, 2030, {"rev": "rev", "ni": "ni", "sh": "sh", "eps": "eps"}, "US$",
    "三情境延伸到 FY2032（v0.2；FY2026A–FY2030 引用上方推導區塊，FY2031 起為收斂法，非驅動因子推導；收斂年度為橘底）",
    "上游市場層（markets/*、台積電顆數）只到 CY2029＝FY2030；FY2031 起：營收年增由 FY2030 年增線性收斂到 FY2032 的長期成長（A＝tp_g＋tp_gd、B＝tp_g、C＝tp_g−tp_gd），"
    "淨利率由 FY2030 線性收斂到中段利潤率（A＝FY2030、B＝FY2030 與十年平均的中點、C＝十年平均 nm10），股數沿用 FY2030 年變動", m10="nm10")
_h = next(r for r in range(1, V.max_row + 1) if V.cell(r, 1).value == "P/E：十年歷史倍數")
TPL, TPN = TP.add_tp_section(wb, V,
    eps={s: [f"PL!{XC[y]}{XR[(s, 'eps')]}" for y in range(2027, 2033)] for s in SC}, e_mon=1,
    fwd={s: [(f"PL!{XC[2028]}{XR[(s, 'eps')]}", "1/12"), (f"PL!{XC[2029]}{XR[(s, 'eps')]}", "11/12")] for s in SC},
    fwd_note="目標時點 2027 年 12 月下旬（同 DCF）的未來 12 個月＝2028 年 1–12 月；會計年度 FY(t)＝t−1 年 2 月～t 年 1 月 → 1/12 × FY2028＋11/12 × FY2029（前版以 2027-10 底為準，用 3/12、9/12）",
    peers=[("AMD", "AMD", 37.90, "2026-11-20", "stockanalysis.com 統計頁 Forward PE 45.09（2026-10-30 頁面，價格 504.8）→ 前瞻 EPS 11.2；P/E＝2026-11-13 基準 47.70（v0.3.13）× Yahoo Finance 日線收盤 2026-11-20 424.39 ÷ 2026-11-13 收盤 534.06（共識 EPS 不變；工作單 px1120；closes_20261109_20261120.csv）；v0.3.11 為 2026-11-13 換算、v0.3.10 為 2026-11-05 基準", "Interested-party（資料商彙整賣方預估）"),
           ("Broadcom", "AVGO", 17.50, "2026-11-20", "stockanalysis.com 統計頁 Forward PE 18.74（2026-10-30 頁面，價格 326.08）→ 前瞻 EPS 17.4；P/E＝2026-11-13 基準 19.95（v0.3.13）× Yahoo Finance 日線收盤 2026-11-20 304.41 ÷ 2026-11-13 收盤 347.01（共識 EPS 不變；工作單 px1120；closes_20261109_20261120.csv）；v0.3.11 為 2026-11-13 換算、v0.3.10 為 2026-11-05 基準", "Interested-party（資料商彙整賣方預估）"),
           ("Marvell", "MRVL", 21.66, "2026-11-20", "stockanalysis.com 統計頁 Forward PE 42.09（2026-10-27 頁面，價格 237.6）→ 前瞻 EPS 5.645；P/E＝2026-11-13 基準 27.77（v0.3.13）× Yahoo Finance 日線收盤 2026-11-20 122.28 ÷ 2026-11-13 收盤 156.76（共識 EPS 不變；工作單 px1120；closes_20261109_20261120.csv）；v0.3.11 為 2026-11-13 換算、v0.3.10 為 2026-11-05 基準", "Interested-party（資料商彙整賣方預估）"),
           ("台積電 ADR", "TSM", 14.96, "2026-11-20", "stockanalysis.com 統計頁 Forward PE 19.07（2026-10-30 頁面，價格 406.13）→ 前瞻 EPS 21.3；P/E＝2026-11-13 基準 18.72（v0.3.13）× Yahoo Finance 日線收盤 2026-11-20 318.71 ÷ 2026-11-13 收盤 398.73（共識 EPS 不變；工作單 px1120；closes_20261109_20261120.csv）；v0.3.11 為 2026-11-13 換算、v0.3.10 為 2026-11-05 基準", "Interested-party（資料商彙整賣方預估）"),
           ("Qualcomm", "QCOM", 16.20, "2026-11-20", "stockanalysis.com 統計頁 Forward PE 20.03（2026-10-29 頁面，價格 185.41）→ 前瞻 EPS 9.257；P/E＝2026-11-13 基準 18.63（v0.3.13）× Yahoo Finance 日線收盤 2026-11-20 149.94 ÷ 2026-11-13 收盤 172.47（共識 EPS 不變；工作單 px1120；closes_20261109_20261120.csv）；v0.3.11 為 2026-11-13 換算、v0.3.10 為 2026-11-05 基準", "Interested-party（資料商彙整賣方預估）")],
    peer_note="券商常用的 AI 運算／半導體大型股同業（GPU、客製 ASIC、代工、手機 SoC）；不含 A 股（Andy 11:53）。前瞻 P/E 口徑為資料商的未來 12 個月共識 EPS，各家 GAAP／non-GAAP 口徑不一",
    cons_tp="cons_tp", cons_note="stockanalysis.com：62 位分析師平均目標價（2026-10-25 頁面）；Interested-party",
    cons_fwd="cons_eps28", cons_fwd_note="共識 FY2028 EPS（In 頁 cons_eps28；FY2029 共識未找到，故 EPS 因素以 FY2028 同年度比較：B＝情境加權 FY2028 EPS ÷ 共識 − 1）",
    ours=lambda L: f"(tp_wA*PL!{XC[2028]}{XR[('A', 'eps')]}+tp_wB*PL!{XC[2028]}{XR[('B', 'eps')]}+tp_wC*PL!{XC[2028]}{XR[('C', 'eps')]})",
    eps28={s: f"PL!{XC[2028]}{XR[(s, 'eps')]}" for s in SC}, hist=f"B{_h + 2}:B{_h + 11}", fmt="#,##0.00",
    method="DCF（v0.3 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加（股權報酬視為費用），以 WACC 折現到 2026 年底（期中慣例；FY2027 只計 2027-01 一個月），"
           "終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, rf)、RONIC＝WACC；EV 加淨現金與權益投資 ÷ 稀釋股數，以 ke 推到 12 個月後並扣除期間股利（DCF 頁、tools/fcff_dcf.py；規格 docs/plan/個股DCF標準規格.md）。"
           "Comparable：AMD、Broadcom、Marvell、台積電 ADR、Qualcomm 前瞻 P/E 中位數 × 12 個月後前瞻 EPS。偏誤方向：C 情境 FY2031 起淨利率收斂到十年平均 31%（低於近年 55% 以上），偏保守；"
           "FY2028 三情境 EPS 幾乎相同，情境差主要來自 FY2029 起；β 取自算產業 β（US 半導體同業 13 家無槓桿 β 中位數 Blume 調整 1.884）以本公司市值 D/E 重新加槓桿（Andy 2026-11-05 22:55）；DCF 對 β、WACC 敏感（Sens 頁）。")
# ---------------- v0.3：標準版 DCF（FCFF＋WACC）——DCF 明細頁＋Val 0.1 節摘要（取代 v0.2 股東現金流法；tools/fcff_dcf.py） ----------------
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = "DCF — 標準版（v0.3）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例）；終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py"
DCFW["A2"] = ("EBIT：FY2027–FY2030 取 PL 推導區塊「營業利益」；FY2031–FY2032（PL 延伸表只有淨利）由淨利還原：EBIT＝淨利 ÷（1 − tx_f）− 其他收益淨額 oth_f（與 PL 延伸表同一稅率、同一其他收益口徑）。"
              "其他收益（主要是現金利息）不進 NOPAT，現金與投資另在評價時加入。折舊、資本支出：FY2026 實績占營收比例（In 頁 da_rev、cx_rev），各年不變；營運資金：近三年平均占營收 × 營收增量。")
FY_X = list(range(2027, 2033))
def _ebit(s_, y):
    return f"PL!{XC[y]}{PB[s_]['oi']}" if y <= 2030 else f"=PL!{XC[y]}{XR[(s_, 'ni')]}/(1-tx_f)-oth_f"
def _tax(s_, y):
    return f"PL!{XC[y]}{PB[s_]['etr']}" if y <= 2030 else "tx_f"
DPATHS = [dict(name=s, label=f"情境 {s}（{ {'A': '樂觀', 'B': '基準', 'C': '保守'}[s] }）", rev={y: f"PL!{XC[y]}{XR[(s, 'rev')]}" for y in FY_X}, rev0=f"PL!{XC[2026]}{XR[(s, 'rev')]}",
              ebit={y: _ebit(s, y) for y in FY_X}, tax={y: _tax(s, y) for y in FY_X}, ebit_note="FY2031 起＝淨利 ÷（1 − tx_f）− oth_f") for s in SC]
RD_ = FD.write_detail(DCFW, 4, DPATHS, FY_X, 1 / 12, title="三情境 FCFF 明細（US$B；FY2027＝2026-02～2027-01，評價日後只計 2027-01）", stub=True)
RD_["end"] = FD.write_checks(DCFW, RD_["end"], nc_bs="22.443+34.143+42.783+51.157-(1+32.366+0.134)-(0.509+4.985)",
                             nc_note="2026-07-26 資產負債表（US$B）：現金 22.443＋有價債務證券 34.143＋有價權益證券 42.783＋非上市權益證券 51.157 − 債務帳面（1.000＋32.366）− 未攤銷折價 0.134 − 營業租賃（0.509＋4.985）") + 1
DCFW.column_dimensions["A"].width = 58; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 13
_r1, _r2 = TPL["eps_h"] - 2, TPL["dcf"]            # 舊 0.1 節（標題列～DCF 目標價列）整段改寫；列數不變，0.2、0.3 節位置不動
assert V.cell(_r1, 1).value.startswith("0.1 DCF"), V.cell(_r1, 1).value
for _rr in range(_r1, _r2 + 1):
    for _cc in range(1, 8):
        V.cell(_rr, _cc).value = None; V.cell(_rr, _cc).fill = PatternFill(); V.cell(_rr, _cc).font = Font()
assert _r2 - _r1 + 1 >= FD.summary_rows(stub=True)
SDCF = FD.write_summary(wb, V, _r1, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], beta_note="自算產業 β 重新加槓桿")   # v0.3.2：模組 v2 beta_note（取代覆寫說明格）
for _k in [k for k in TPL if k.startswith(("eps", "cf")) or k in ("po", "tv", "h1")]:
    del TPL[_k]
TPL.update(dcf=SDCF["dcf"], dcfv=SDCF["v12"], tvsh=SDCF["tvsh"])
_tp = V.cell(TPL["tp"], 2)
_tp.value = f"=tp_w_dcf*B{SDCF['dcf']}+(1-tp_w_dcf)*B{TPL['comp']}"
V.cell(TPL["band"], 2).value = f"=D{SDCF['v12']}"; V.cell(TPL["band"], 3).value = f"=B{SDCF['v12']}"
V.cell(TPL["band"], 5).value = "B＝C 情境 DCF 價值、C＝A 情境 DCF 價值（皆已推到 12 個月後）"
_tvs = FD.write_sens(SE, 26, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${TPL['comp']}", base_ref=f"Val!$B${TPL['tp']}", beta_du="beta_du")   # β＝β_u ∓ beta_du 重新加槓桿；美國公司不加美元口徑案例（＝基準）
assert _tvs[2] <= 40, _tvs
TP.dump_rowmap(TPL, TPN, XH, XR, XC, 26)
TP.yellow_inputs(IN)
FD.yellow(IN, FD.JUDG + ("beta_u",))
RD.cell(len(lines) + 1, 1, "v0.2（2026-10-25）：(1) 目標價改為 DCF 與 Comparable 加權（Val 頁最前面「0. 目標價」：0.1 DCF 股東權益現金流、0.2 Comparable 同業前瞻 P/E、0.3 結論；Val 既有內容整體下移，公式一併改寫）；"
        "v0.1.2 的「0. 目標價與上檔空間」改名「舊法：規則值情境加權（參考）」保留在 Val 頁末。(2) PL 頁末新增三情境延伸到 FY2032：FY2031 起為收斂法，非驅動因子推導（上游市場層只到 CY2029＝FY2030）。"
        "(3) 現價更新到 2026-10-23 收盤 210.96（markets/invest_map/data/prices.csv）。(4) In 頁 M 節新增目標價參數（黃底，Andy 可改）；Sens 頁新增 tp_r、tp_g、tp_w_dcf 對加權目標價的影響。FY2026–FY2030 既有數字不變。")
RD.cell(len(lines) + 2, 1, "情境對應（v0.2 延伸期）：A＝順利（基準顆數）、B＝平平（CY2028 顆數 ×0.8、CY2029 ×0.85）、C＝不如預期（CY2028–29 ×0.6）。三情境在 FY2027 相同、FY2028 幾乎相同（只差 LPDDR 成本），DCF 的情境差異主要來自 FY2029 之後。本版未做先驗，無 Andy 合理 P/E 對照。")


# ---------------- v0.2.1：上檔空間級距、投資建議、重點觀察（Andy 2026-10-25 14:00、14:17）；各頁只在現有最後一列之後追加，不位移既有列 ----------------

# (A) 自由現金流（算力收支 2026-10-25 請求；地圖依列標籤「自由現金流」抽數）：In、PL、Sources 只在現有最後一列之後追加
_ir = IN.max_row + 2
IN.cell(_ir, 1, "N. 自由現金流假設（v0.2.1 新增；FY2026 實績為錨，各年營收 × 比率）").font = BOLD
for _j, (_k, _it, _v, _s1) in enumerate((("da_rev", '折舊 ÷ 營收（含無形資產攤銷；自由現金流用）', '=2.843/215.938', 'NVIDIA FY2026 10-K 現金流量表（會計年度至 2026-01-25）：Depreciation and amortization 2,843 ÷ 營收 215,938（US$M）'),
                                        ("cx_rev", '資本支出 ÷ 營收（購置不動產、廠房設備與無形資產；自由現金流用）', '=6.042/215.938', '同上：Purchases related to property and equipment and intangible assets 6,042 ÷ 營收 215,938（US$M）')), 1):
    IN.cell(_ir + _j, 1, _k); IN.cell(_ir + _j, 2, _it); IN.cell(_ir + _j, 3, "%"); IN.cell(_ir + _j, 5, _v); IN.cell(_ir + _j, 5).number_format = "0.00%"
    IN.cell(_ir + _j, 7, "Verified"); IN.cell(_ir + _j, 8, _s1); IN.cell(_ir + _j, 9, '各年沿用 FY2026 比率（Assumed：比率不變）；FY2025 為 1.43%／2.48%（1,864、3,236 ÷ 130,497）')
    wb.defined_names[_k] = DefinedName(_k, attr_text=f"In!$E${_ir + _j}")
FCY = list(range(2027, 2033))
_pr = PL.max_row + 2
PL.cell(_pr, 1, "v0.2.1 新增：每年自由現金流＝淨利（延伸表）＋營收 × da_rev − 營收 × cx_rev（In 頁 N 節；FY2026 比率沿用）；不含營運資金變動。欄位：各情境 × 各年度").font = BOLD
hdr(PL, _pr + 1, ["項目", "單位"] + [f"FY{y} {s}" for s in SC for y in FCY] + ["說明"])
FCF_ROW = _pr + 2
PL.cell(FCF_ROW, 1, "自由現金流（淨利＋折舊 − 資本支出；不含營運資金變動）"); PL.cell(FCF_ROW, 2, "US$B")
for _j, (_s, _y) in enumerate([(s, y) for s in SC for y in FCY]):
    _c = XC[_y]; _ni = XR[(_s, "ni")]; _rv = XR[(_s, "rev")]
    PL.cell(FCF_ROW, 3 + _j, f"={_c}{_ni}+{_c}{_rv}*da_rev-{_c}{_rv}*cx_rev").number_format = "0.0"
PL.cell(FCF_ROW, 3 + len(SC) * len(FCY), '淨利＝PL 延伸表「淨利（延伸表）」（GAAP 扣除權益證券損益，含股票薪酬，近似公司自 Q1 FY27 起的 non-GAAP）；折舊含收購無形資產攤銷（GAAP 淨利已扣），加回一致')
_sr = SO.max_row + 1
for _j, (_a, _b) in enumerate([('自由現金流假設 da_rev、cx_rev：NVIDIA FY2026 10-K 現金流量表 [Verified]', 'https://www.sec.gov/Archives/edgar/data/1045810/000104581026000021/nvda-20260125.htm（數字經 https://sec-api.io/media/prompts/nvidia-financial-statements/report.html 抽出：D&A 2,843、資本支出 6,042、營收 215,938，US$M）'), ('自由現金流各年比率沿用 FY2026 [Assumed]', '折舊、資本支出占營收比例 FY2027 起不變；未含營運資金變動')]):
    SO.cell(_sr + _j, 1, _a); SO.cell(_sr + _j, 2, _b)
_up = next(r for r in range(1, V.max_row + 1) if V.cell(r, 1).value == "上檔空間：加權目標價")
GRADE_ROW = V.max_row + 2; REC_ROW = GRADE_ROW + 1
V.cell(GRADE_ROW, 1, "上檔空間級距")
V.cell(GRADE_ROW, 2, f'=IF(B{_up}>0.5,"大於 50%",IF(B{_up}>0.25,"25%–50%",IF(B{_up}>=0,"0%–25%",IF(B{_up}>=-0.25,"0%～−25%",IF(B{_up}>=-0.5,"−25%～−50%","小於 −50%")))))')
V.cell(GRADE_ROW, 5, f"以「上檔空間：加權目標價」（B{_up}）分六級（Andy 2026-10-25 14:00）")
V.cell(REC_ROW, 1, "投資建議")
V.cell(REC_ROW, 2, f'=IF(B{_up}>0.5,"強力買進",IF(B{_up}>0.25,"買進",IF(B{_up}>=-0.25,"中立",IF(B{_up}>=-0.5,"放空","強力放空"))))')
V.cell(REC_ROW, 5, "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空")
OBS = ['目標價 US$252（DCF 235、Comparable 269 各半），比現價 210.96（2026-10-23）高 19.4%，級距 0%–25%；Comparable 單獨為 +27.4%。上檔來自倍數不是 EPS：本模型 FY2028 EPS（情境加權）14.73 比共識 15.91 低 7.4%，但現價只有共識 FY2028 EPS 的 13.3 倍，低於同業（AMD、Broadcom、Marvell、台積電 ADR、Qualcomm）前瞻 P/E 中位數 19.6 倍；共識目標價 328.95 隱含 20.7 倍，與同業只差 5.4%。', '情境分歧從 FY2029 起：FY2028 EPS 三情境 14.72～14.74 幾乎相同，FY2029 A／B／C 為 15.82／13.26／9.92、FY2030 為 18.36／16.18／11.43，DCF 價格帶 129～313。核心問題（CY2028 顆數持平後 EPS 能否成長）在 B 情境的答案是 FY2029 先降 10.0%、FY2030 再回升 22.0%。', '最敏感的是 NVIDIA 顆數：顆數 ×0.9 時 FY2028 EPS −9.9%；ASIC 金額份額 +5pt 時 −6.6%；HBM／LPDDR 全額吸收時 −4.8%（Sens 頁）。下一個檢驗點是 Q4 FY27 財報（約 2027-02）：營收對照 Q4 指引 1,300 億美元 ±3%，以及 Q1 FY28 指引。']   # 重點觀察（與 README.md 相同文字；數字取自重算後的 Val／PL／Sens 頁）
_rr = RD.max_row + 1
RD.cell(_rr, 1, 'v0.2.1（2026-10-25）：補上檔空間級距、投資建議、重點觀察（數值不變）。Val 頁末新增「上檔空間級距」「投資建議」兩列（Andy 2026-10-25 14:00、14:17 固定規則），README 頁末新增投資建議與重點觀察三點；既有儲存格位置與數值不變。另依算力收支 2026-10-25 請求，PL 頁末新增「自由現金流（淨利＋折舊 − 資本支出；不含營運資金變動）」一列（三情境 × 各年度），In 頁末新增 da_rev、cx_rev 兩個比率（最近完整會計年度實績）。')
RD.cell(_rr + 1, 1, f'="投資建議："&Val!B{REC_ROW}&"（依上檔空間固定規則）"').font = Font(bold=True)
for _j, _t in enumerate(OBS, 1): RD.cell(_rr + 1 + _j, 1, f"重點觀察 {_j}：" + _t)
# v0.3：重點觀察 2 的 DCF 價格帶改用公式（下游 tools/target_summary 讀本列文字；其餘數字為 PL 頁 EPS，v0.3 不變）
_o2 = OBS[1].split("DCF 價格帶 129～313")
assert len(_o2) == 2
RD.cell(_rr + 3, 1, '="重點觀察 2：' + _o2[0] + 'DCF 價格帶 "&TEXT(Val!B' + str(TPL["band"]) + ',"0")&"～"&TEXT(Val!C' + str(TPL["band"]) + ',"0")&"（v0.3 標準版 DCF）' + _o2[1] + '"')
if os.environ.get("RATING_ROWMAP"):   # 除錯用：輸出新增列號（供撰寫 html.json）；CI 不設此變數
    print("ROWMAP", GRADE_ROW, REC_ROW, _rr, _rr + 1, _rr + 2, FCF_ROW)


order =["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]

# ---------------- 分部原則第 3 條（2026-10-28）：核對列與宣告（追加於工作表最後，不位移既有列，數值不變） ----------------
import os as _os2, sys as _sys2
_sys2.path.insert(0, _os2.path.join(_os2.path.dirname(_os2.path.dirname(_os2.path.abspath(__file__))), "tools", "segment_check"))
from addrow import add_check
add_check(Q, seg_rows=[5, 6], total_row=4, cols="BCDEFGHIJK", rnd=3, note="分部原則第 3 條（2026-10-28 追加）：Edge Computing 為差額；分部宣告見 segments.json")
RD.cell(RD.max_row + 1, 1, "v0.2.2（2026-10-28）：分部原則重建（數值不變）。Q 頁最後追加核對列「檢查：分部合計 − 合併營收」；官方分部與子列宣告見 segments.json。")
if isinstance(RD.cell(1, 1).value, str): RD.cell(1, 1).value = RD.cell(1, 1).value.replace("v0.2.1", "v0.2.2")

wb._sheets = [wb[n] for n in order]
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "nvidia")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, "v0.2.3", "2026-10-30")  # v0.2.3：In 頁版面（個股模型原則第 8 節；數值不變）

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
def _wta_tp(SE, r0, Rw, years, last_up, keys, L, XC, XR, fwd, m10, fmt, unit):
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
    mT = f"(${lc}${rr['nm']}+{M10})/2"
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
    # v0.3：DCF 改為標準版（FCFF＋WACC）：本路徑在 DCF 頁另寫一個明細區塊（tools/fcff_dcf.py，與三情境同式）
    _P = dict(name="W", label="Wattonomics 錨定（情境 B × wta；Sens 案例，未進基準）", rev={y: f"Sens!{XC[y]}{rr['rev']}" for y in range(2027, 2033)}, rev0=f"Sens!{XC[2026]}{rr['rev']}",
              ebit={y: (f"Sens!{XC[y]}{Rw['oi']}" if y <= last_up else f"=Sens!{XC[y]}{rr['ni']}/(1-tx_f)-oth_f") for y in range(2027, 2033)},
              tax={y: (f"Sens!{XC[y]}{Rw['etr']}" if y <= last_up else "tx_f") for y in range(2027, 2033)}, ebit_note="FY2031 起＝淨利 ÷（1 − tx_f）− oth_f")
    RW = FD.write_detail(wb["DCF"], RD_["end"] + 1, [_P], list(range(2027, 2033)), 1 / 12, title="Sens 案例路徑：Wattonomics 錨定（情境 B × wta）FCFF 明細", stub=True)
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
SE.cell(_w0 + 2, 1, f"做法：認列顆數乘數（k_rec × Sens 乘數）自 CY2027（FY2028）起再乘 wta（FY2028＝wta_27、FY2029＝wta_28、FY2030＝wta_29）；運算顆數與網通營收同乘（網通與顆數成正比），Edge 不乘；FY2027（≈CY2026）為錨點不變。FY2031 起沿用 PL 延伸表情境 B 的收斂法。主表第 {nn + 3} 列另列本案例（相對基準＝情境 A）。")
_t0 = _w0 + 4
_W = None
SB_W = engine(SE, _t0 + 7, "案例區塊：Wattonomics 錨定（情境 B × wta）", scn="B", wta=WTA_D)
_W = _wta_tp(SE, SB_W["end"] + 1, SB_W, FYS, 2030, {"rev": "rev", "ni": "ni", "sh": "sh", "eps": "eps"}, TPL, XC, XR, [(2028, "1/12"), (2029, "11/12")], "nm10", "#,##0.00", "US$")
_e = lambda s_, y: f"PL!{XC[y]}{XR[(s_, 'eps')]}"
_wta_table(SE, _t0, [("FY2027 EPS", "0.00"), ("FY2028 EPS", "0.00"), ("FY2029 EPS", "0.00"), ("目標價", "#,##0.00")],
           [("基準（Sens 主表基準＝情境 A；目標價＝情境加權）", [_e("A", 2027), _e("A", 2028), _e("A", 2029), _W["tp_base"]]),
            ("情境 B（案例底）", [_e("B", 2027), _e("B", 2028), _e("B", 2029), _W["tp_b"]]),
            ("Wattonomics 錨定（情境 B × wta）", [_W["eps"](2027), _W["eps"](2028), _W["eps"](2029), _W["tp_w"]])])
assert SE.cell(nn + 3, 1).value is None
put_case(nn + 3, "Wattonomics 錨定（情境 B × wta）", f"情境 B；CY2027 起顆數與網通 × wta（本頁第 {_w0} 列起）", SB_W, "")
for _c, _src in (("F", "F4"), ("K", "K4")):   # 隱含價欄：Val 頁於 v0.2 整體下移，沿用基準列的引用
    SE[f"{_c}{nn + 3}"] = SE[_src].value.replace("4*", f"{nn + 3}*", 1)
# ---------------- v0.2.4（2026-11-05）：只改展示層——README 頁「展示層」「命題回覆」「本版要點」三段（個股 HTML 版面規格 v1.0；公式帶數字，其他頁不變） ----------------
def _fr(ws, prefix, start=1):
    for _r in range(start, ws.max_row + 1):
        _v = ws.cell(_r, 1).value
        if isinstance(_v, str) and _v.strip().startswith(prefix): return _r
    raise KeyError((ws.title, prefix))
_VB = lambda k: f"Val!B{TPL[k]}"
_E = lambda s_, y: f"PL!{XC[y]}{XR[(s_, 'eps')]}"
_vadj = _fr(V, "相對倍數調整係數"); _vband = TPL["band"]
_r_sh = _fr(RC, "2027 年 NVIDIA 金額份額（加速器晶片"); _r_ush = _fr(RC, "2027 年 NVIDIA 顆數份額")
_r_gm = _fr(RC, "FY2028 毛利率 vs 指引"); _r_gm27 = _fr(RC, "認列後 FY2027 毛利率"); _r_dgm = _fr(RC, "FY2028 毛利率 − FY2027 毛利率"); _r_hbm = _fr(RC, "HBM 成本占由下而上營收")
_s_u = _fr(SE, "NVIDIA 顆數係數 低"); _s_asic = _fr(SE, "ASIC 金額份額 +5pt"); _s_a0 = _fr(SE, "HBM／LPDDR 吸收比例 0"); _s_a1 = _fr(SE, "HBM／LPDDR 吸收比例 1")
_s_flat = _fr(SE, "CY2029 顆數與 CY2028 持平"); _s_wta = _fr(SE, "Wattonomics 錨定（情境 B × wta）")
_T = lambda x, f: f'TEXT({x},"{f}")'
_PP = lambda x: f'TEXT(({x})*100,"0.0")'
_SG = '"+0.0%;-0.0%"'
RD.cell(1, 1).value = (RD.cell(1, 1).value.replace("v0.2.2", "v0.3.3") + "；v0.2.4（2026-11-05）只改展示層（README 展示層、命題回覆與本版要點三段，HTML 新版面 v1.0）"
                       "；v0.3（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），Comparable、情境權重、DCF 權重 50% 與投資建議規則不變"
                       "；v0.3.1（2026-11-05）β 改自算產業 β（US 半導體同業中位數 Blume 調整 1.884 重新加槓桿；Andy 2026-11-05 22:55），其他輸入不變"
                       "；v0.3.2（2026-11-05）換用共用模組 tools/fcff_dcf.py v2：淨現金由資產負債表日 2026-07-26 滾到評價日 2026-12-31（stub 期 FCFF − 已宣告股利）、β 敏感度改 β_u ± 0.3 重新加槓桿"
                       "；v0.3.3（2026-11-06）第三輪修正：現價與 Comparable 同業報價統一到 2026-11-04 收盤；展示文字（情境名稱、來源字樣、舊重點觀察、級距列名、stub 口徑說明）與 HTML 主表")
_r = RD.max_row + 2; _r0 = _r
RD.cell(_r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.2.4 新增，A3、A4、A21–A24 原文保留給下游）").font = Font(bold=True); _r += 1
RD.cell(_r, 1, "命題：NVIDIA 的營收＝加速器顆數 × 每顆售價＋網通附掛；ASIC 競爭與 HBM 漲價會壓縮份額與毛利，而股價取決於加速器顆數持平之後 EPS 還能不能成長。四個問題如下。"); _r += 1
RD.cell(_r, 1, f'="命題 1：ASIC 會把 NVIDIA 的加速器金額份額壓到多少——命題設定日曆年 2027 年約 "&TEXT(th_sh_lo,"0%")&"～"&TEXT(th_sh_hi,"0%")&"。"'); _r += 1
RD.cell(_r, 1, '="命題 2：HBM 漲價會把毛利率壓低多少——命題設定約 2～3 個百分點（FY2028 對 FY2027）。"'); _r += 1
RD.cell(_r, 1, "命題 3：加速器顆數在 2028 年（CY2028＝FY2029）持平以後，NVIDIA 的 EPS 還能不能成長（看 FY2030 相對 FY2029）。"); _r += 1
RD.cell(_r, 1, f'="命題 4：現價約為 2027 年（FY2028）EPS 的 "&TEXT(th_mult,"0.0")&" 倍，這是低估，還是見頂前的折價。"'); _r += 1
RD.cell(_r, 1, f'="重點 1：加權目標價約 "&{_T(_VB("tp"), "0.00")}&" 美元，比現價 "&TEXT(px,"0.00")&" 高 "&{_T(_VB("up"), "0.0%")}&"，投資建議「"&Val!B{REC_ROW}&"」。"&IF({_VB("dcf")}<px,"上檔全部來自 Comparable，不是 DCF","上檔由 DCF 與 Comparable 共同貢獻")&"：加權上檔中 Comparable 貢獻 "&TEXT((1-tp_w_dcf)*(tp_comp_adj-px)/px,{_SG})&"、DCF 貢獻 "&TEXT(tp_w_dcf*({_VB("dcf")}-px)/px,{_SG})&"（標準版 DCF 目標價 "&{_T(_VB("dcf"), "0.00")}&" 低於現價）。Comparable 用相對倍數調整後的 "&TEXT(tp_comp_adj,"0.00")&"（同業前瞻本益比中位數 "&{_T(_VB("med"), "0.0")}&" 倍 × NVIDIA 過去十年相對同業的倍數比 "&TEXT(Val!B{_vadj},"0.00")&"）；不做這個調整的 Comparable 只有 "&{_T(_VB("comp"), "0.00")}&"（上檔 "&{_T(_VB("upc"), "0.0%")}&"），所以主因是倍數（尤其是相對倍數調整），不是盈餘：本模型 FY2028 EPS（情境加權）比共識低 "&TEXT(-{_VB("geps")},"0.0%")&"（同一會計年度比較）。"'); _r += 1
RD.cell(_r, 1, f'="重點 2：三種情境在 FY2028 幾乎一樣、分歧從 FY2029 開始：FY2028 EPS 約 "&{_T(_E("B", 2028), "0.00")}&" 美元；FY2029 情境 A（樂觀）／B（基準）／C（保守）為 "&{_T(_E("A", 2029), "0.00")}&"／"&{_T(_E("B", 2029), "0.00")}&"／"&{_T(_E("C", 2029), "0.00")}&"，FY2030 為 "&{_T(_E("A", 2030), "0.00")}&"／"&{_T(_E("B", 2030), "0.00")}&"／"&{_T(_E("C", 2030), "0.00")}&"。DCF 價格帶（推到約 12 個月後）從情境 C 的 "&TEXT(Val!B{_vband},"0.0")&" 到情境 A 的 "&TEXT(Val!C{_vband},"0.0")&"，"&IF(Val!C{_vband}<px,"三個情境都低於現價","情境 C 低於現價")&"。"'); _r += 1
RD.cell(_r, 1, f'="重點 3：單一輸入中最敏感的是 NVIDIA 的出貨顆數。顆數 ×0.9 時 FY2028 EPS "&TEXT(Sens!E{_s_u},{_SG})&"；ASIC 金額份額多 5 個百分點時 "&TEXT(Sens!E{_s_asic},{_SG})&"；HBM／LPDDR 漲價全由 NVIDIA 吸收時 "&TEXT(Sens!E{_s_a1},{_SG})&"。若改用 Wattonomics 錨定的產業量（情境 B × 錨定係數，敏感度案例、未進基準），FY2028 EPS "&TEXT(Sens!E{_s_wta},{_SG})&"、單一路徑目標價 "&TEXT(Sens!{_W["tp_w"]},"0.00")&"。"'); _r += 1
RD.cell(_r, 1, f'="重點 4：v0.3 起 DCF 改為標準版（無槓桿自由現金流折現），DCF 目標價降為 "&{_T(_VB("dcf"), "0.00")}&"（舊法為股東現金流、折現率 10%；新舊數字對照見版本沿革）。主因是折現率：WACC "&TEXT(wacc,"0.0%")&"（股權成本 "&TEXT(ke,"0.0%")&"＝rf "&TEXT(rf,"0.0%")&" ＋ β "&TEXT(beta,"0.00")&" × ERP "&TEXT(erp,"0%")&"；β 為自算產業 β（US 半導體同業中位數 Blume 調整）依本公司市值 D/E 重新加槓桿，ERP 5% 與 RONIC＝WACC 為假設），高於舊法的 10%。終值現值占情境 B 企業價值 "&TEXT(Val!C{SDCF["tvsh"]},"0%")&"，隱含終值 EV／EBITDA 約 "&TEXT(Val!C{SDCF["mult"]},"0.0")&" 倍（RONIC＝WACC 時終值約為 FY2033 NOPAT 的 1 ÷ WACC＝"&TEXT(1/wacc,"0.0")&" 倍），DCF 參數中加權目標價對折現率最敏感（ERP 4%／6% 時 "&TEXT(Sens!D{_tvs[0] + 2},{_SG})&"／"&TEXT(Sens!F{_tvs[0] + 2},{_SG})&"；WACC ±1pt 時 "&TEXT(Sens!D{_tvs[0]},{_SG})&"／"&TEXT(Sens!F{_tvs[0]},{_SG})&"；以情境加權目標價為基準）。"'); _r += 1
_r += 1
RD.cell(_r, 1, "命題回覆（HTML 用；依本模型計算回答開頭四個命題）").font = Font(bold=True); _r += 1
RD.cell(_r, 1, f'="ASIC 會把 NVIDIA 的金額份額壓到多少？答：本模型（三情境相同）日曆年 2027 年 NVIDIA 的加速器金額份額約 "&TEXT(Recon!C{_r_sh},"0.0%")&"（模組層級），落在命題區間的下緣；顆數份額只有約 "&TEXT(Recon!C{_r_ush},"0.0%")&"，因為 ASIC 每顆金額遠低於 GPU。份額是市場層顆數與各家每顆金額假設算出來的，不是公司揭露。若 ASIC 金額份額再多 5 個百分點，FY2028 EPS "&TEXT(Sens!E{_s_asic},{_SG})&"。"'); _r += 1
RD.cell(_r, 1, f'="HBM 漲價會把毛利率壓低多少？答：比命題多。情境 B FY2028 毛利率 "&TEXT(Recon!E{_r_gm},"0.0%")&"，比 FY2027 錨點 "&TEXT(Recon!B{_r_gm27},"0.0%")&" 低 "&{_PP(f"-Recon!E{_r_dgm}")}&" 個百分點，也比公司 FY2028 指引中點低 "&{_PP(f"-Recon!F{_r_gm}")}&" 個百分點；同期 HBM 成本占營收（吸收前）上升 "&{_PP(f"Recon!E{_r_hbm}")}&" 個百分點。基準假設 NVIDIA 吸收一半漲價（假設，公司未揭露）；全額轉嫁時 FY2028 EPS "&TEXT(Sens!E{_s_a0},{_SG})&"，全額吸收時 "&TEXT(Sens!E{_s_a1},{_SG})&"。"'); _r += 1
RD.cell(_r, 1, f'="顆數持平以後 EPS 還能不能成長？答：能，但幅度小。敏感度案例「CY2029 顆數與 CY2028 持平」（以情境 A 為底、網通同步持平）中，FY2030 EPS 只比 FY2029 "&TEXT(Sens!N{_s_flat},{_SG})&"（情境 A 原本為 "&TEXT(Sens!N4,{_SG})&"）。情境 B（基準）的顆數在 CY2028 先降到原始的 "&TEXT(um28_B,"0.00")&" 倍，FY2029 EPS "&{_T(_E("B", 2029), "0.00")}&" 比 FY2028 的 "&{_T(_E("B", 2028), "0.00")}&" 低 "&TEXT(1-{_E("B", 2029)}/{_E("B", 2028)},"0.0%")&"；CY2029 顆數回升後，FY2030 回到 "&{_T(_E("B", 2030), "0.00")}&"（"&TEXT({_E("B", 2030)}/{_E("B", 2029)}-1,{_SG})&"）。"'); _r += 1
RD.cell(_r, 1, f'="現價是低估，還是見頂前的折價？答："&IF({_VB("dcf")}<px,"兩種估值方法給出相反的答案：Comparable 認為現價偏低、標準版 DCF 認為現價偏貴；加權結果偏向低估，但結論全部來自倍數。","兩種估值方法都偏向低估。")&"現價 "&TEXT(px,"0.00")&" 約為本模型情境 B FY2028 EPS 的 "&TEXT(Val!C{_fr(V, "現價 ÷ FY2028 EPS（模型）")},"0.0")&" 倍，低於同業前瞻本益比中位數 "&{_T(_VB("med"), "0.0")}&" 倍（同業為目前的未來 12 個月口徑，與 FY2028 時點相近但不完全相同）。標準版 DCF（WACC "&TEXT(wacc,"0.0%")&"）的目標價 "&{_T(_VB("dcf"), "0.00")}&"，相對現價 "&TEXT({_VB("dcf")}/px-1,{_SG})&"；三情境 DCF 價值（推到 12 個月後）為 "&TEXT(Val!B{_vband},"0.0")&"～"&TEXT(Val!C{_vband},"0.0")&"。"&IF(Val!C{_vband}<px,"三個情境都低於現價：在這個折現率（β 為自算產業 β 重新加槓桿、ERP 5% 為假設）下只看 DCF，現價不是低估而是偏貴。","")&"加權目標價 "&{_T(_VB("tp"), "0.00")}&"（"&TEXT({_VB("up")},{_SG})&"）的上檔來自 Comparable 的相對倍數調整：不做調整時加權目標價約 "&TEXT(tp_w_dcf*{_VB("dcf")}+(1-tp_w_dcf)*{_VB("comp")},"0.00")&"（"&TEXT((tp_w_dcf*{_VB("dcf")}+(1-tp_w_dcf)*{_VB("comp")})/px-1,{_SG})&"）。"'); _r += 1
_r += 1
RD.cell(_r, 1, "本版要點與版本沿革（HTML 附錄用）").font = Font(bold=True); _r += 1
RD.cell(_r, 1, "v0.3.3（2026-11-06）：第三輪修正。(0) 現價改 2026-11-04 收盤 200.13（Yahoo Finance；原 2026-10-23 210.96），Comparable 同業前瞻 P/E 改為 2026-11-04 收盤 ÷ 資料商前瞻 EPS（stockanalysis 統計頁 10-29～10-30 的價格 ÷ Forward PE），重算上檔空間與投資建議；rf 不變。(1) 情境名稱統一為 A（順利）／B（平平）／C（不如預期）（In、Val、DCF、README、HTML）。(2) 來源欄刪除工具字樣（改寫「未取得」），β 來源引用 docs/plan/自算產業β_20261105.md。(3) README「重點觀察 1」刪除 2026-10-29 相對倍數調整前撰寫的舊說明（其中數字已過時）。(4) Val「上檔空間級距」列名改「上檔空間級距（六級，供分組）」，投資建議仍依五級規則。(5) Stub 期說明改寫實際口徑：含 stub 期會計年度（FY2027＝2026-02～2027-01）FCFF × stub_frac。(6) HTML：DCF 彙總主表直接顯示「＋Stub 期 FCFF」「淨現金滾到評價日」；情境驅動表年度不加千分位、百分比格式化；橫幅標明金額單位美元。"); _r += 1
RD.cell(_r, 1, '="v0.3.2（2026-11-05）：換用共用模組 tools/fcff_dcf.py v2（工作單第二輪修正 Part 一；Andy 2026-11-05 23:16 定案）。(1) Stub 期：資產負債表日 2026-07-26（10-Q）與評價日 2026-12-31 不同，淨現金滾到評價日＝資產負債表淨現金與投資 "&TEXT(dcf_nc,"0.0")&"＋stub 期 FCFF（各情境 FY2027 FCFF × stub_frac "&TEXT(stub_frac,"0.000")&" 年；情境 B "&TEXT(Val!C' + str(SDCF["stub"]) + ',"0.0")&"）− 已宣告股利 "&TEXT(stub_div,"0.00")&"（每股 0.25 美元，2026-10-01 發放；買回無已宣告金額、不扣）＝"&TEXT(Val!C' + str(SDCF["ncr"]) + ',"0.0")&"（US$B）。DCF 目標價 121.28 → "&TEXT(Val!B' + str(SDCF["dcf"]) + ',"0.00")&"、加權目標價 297.80 → "&TEXT(Val!B' + str(TPL["tp"]) + ',"0.00")&"（上檔 "&TEXT(Val!B' + str(TPL["up"]) + ',"+0.0%")&"，"&Val!B' + str(REC_ROW) + '&"）。(2) β 敏感度：低／高改為 β_u ∓ 0.3 各自重新加槓桿（In 頁 beta_du 取代 beta_med）。(3) ke 說明格改由模組參數 beta_note 提供；In 頁 M2 標題不寫版號。資本支出、折舊：本模型沒有逐年資本支出／折舊列（只有 FY2026 實績比率 da_rev、cx_rev），維持占營收比例。美國公司不加「美元口徑折現」案例（＝基準）。PL、Comparable、情境權重不變。"'); _r += 1
RD.cell(_r, 1, "v0.3.1（2026-11-05）：β 改自算產業 β（Andy 2026-11-05 22:55，取代 Damodaran 表）：US 半導體同業 13 家（Yahoo Finance 月報酬 2021-11～2026-10，對 S&P 500 迴歸，Hamada 去槓桿、現金修正）無槓桿 β 中位數 2.32，Blume 調整 0.67β＋0.33＝1.884，以本公司市值 D/E 與稅率重新加槓桿；Sens 低／高＝中位數 × 0.8 再 Blume／中位數未調整（同式重新加槓桿）。v0.3 的 Damodaran 美國 Semiconductor 1.50 與資料商 β 輸入列刪除；評價日 2026-12-31 不變；其他輸入不變。"); _r += 1
RD.cell(_r, 1, "v0.3（2026-11-05）：模型改版——DCF 改為標準版（Andy 2026-11-05 20:42、20:45）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，以 WACC 折現（ke＝rf＋β ×（ERP＋CRP），rf 5.00%、β＝Damodaran 美國半導體產業無槓桿 β（現金修正 1.50）以市值 D/E 重新加槓桿（Hamada；Andy 2026-11-05 21:21 確認，取代首版的資料商 β Blume 調整中位數 1.83）、ERP 5%、CRP 0），終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, rf)、RONIC＝WACC；EV 加淨現金與權益投資 ÷ 稀釋股數，以 ke 推到 12 個月後並扣除期間股利（每季 0.25 美元 × 4）。新增 DCF 頁（共用模組 tools/fcff_dcf.py），Val 0.1 節改為 WACC 與 DCF 彙總，Sens 目標價參數改為 WACC、β、ERP、g、RONIC、資本支出、營運資金、權益投資、終值替代法（FCFF ×（1＋g））與 DCF 權重；刪除 tp_r、tp_roe，tp_g 只留給 PL 延伸期收斂。PL、Comparable、情境權重不變。"); _r += 1
RD.cell(_r, 1, "v0.2.4（2026-11-05）：只改展示層——README 頁新增「展示層」「命題回覆」「本版要點」三段（公式帶數字），HTML 改用個股 HTML 版面規格 v1.0（tools/company_html/relayout.py）；README 以外逐格與 v0.2.3 相同，敏感度沿用。"); _r += 1
for _p in ("v0.2.3", "2026-10-29", "v0.2.2", "v0.2.1", "v0.2（", "v0.1.2", "v0.1.1"):
    RD.cell(_r, 1, f"=A{_fr(RD, _p)}"); _r += 1
from openpyxl.styles import Alignment as _AL
for _rr in range(_r0, _r): RD.cell(_rr, 1).alignment = _AL(wrap_text=True, vertical="top")
# ---------------- 第三輪修正（2026-11-06）：展示文字統一（情境名稱、來源字樣、舊重點觀察、級距列名、stub 口徑說明）；只改文字，不改數值 ----------------
import re as _re3
def _r3_fix(wb, ver, stub_fy, extra=()):
    """ver：本版版號；stub_fy：stub FCFF 所用會計年度的說明；extra：公司自訂 (regex, 取代) 清單（先套用）"""
    subs = list(extra) + [
        (r"(情境 ?A[^（）\n\"]{0,8})（樂觀）", r"\1（順利）"), (r"(情境 ?B[^（）\n\"]{0,8})（基準）", r"\1（平平）"),
        (r"(情境 ?C[^（）\n\"]{0,8})（(?:保守|下檔|悲觀)）", r"\1（不如預期）"),
        (r"／B（基準）", "／B（平平）"), (r"／C（(?:保守|下檔|悲觀)）", "／C（不如預期）"),
        (r"在?(?:本|建置)環境(?:中)?(?:無法開啟|找不到|取不到)(?:（未找到）)?", "未取得"),
        (r"無法開啟：未找到", "未取得"), (r"無法開啟", "未取得"), (r"取不到", "未取得"), (r"，已抓取", ""), (r"已逐頁抓取", "已逐頁讀取"), (r"已抓取", "已讀取"), (r"抓取", "取得"),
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
_r3_fix(wb, "v0.3.3", "FY2027＝2026-02～2027-01", extra=[(r'"（2026-10-23）"', '"（2026-11-20）"')])
PX1120_NOTE = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'px1120_note_row.txt'), encoding='utf-8').read().strip()
# ---------------- v0.3.4（2026-11-06）：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守（本資料夾 px1105_post.py；只改文字） ----------------
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import px1105_post  # noqa: E402
print(px1105_post.apply(wb, os.path.dirname(os.path.abspath(__file__)), "v0.3.4", "v0.3.3", "v0.3.3（2026-11-06）"))
# ---------------- v0.3.5／v0.3.6（2026-11-11）：NVIDIA v0.3.4 驗收採用規劃書（本資料夾 v035_post.py） ----------------
import v035_post  # noqa: E402
print(v035_post.apply(wb, os.path.dirname(os.path.abspath(__file__)), dict(STAGE=STAGE, V36=V36, V36P=V36P, OVR=OVR, MW=MW, PB=PB, SUMR=SUMR, FC=FC, XC=XC, XR=XR, TPL=TPL, SB=SB, K_ROW=K_ROW, REC_ROW=REC_ROW, SDCF=SDCF, W_TP=_W["tp_w"])))
# ---------------- v0.3.7（2026-11-14）：個股 HTML 版面規格 v1.3 試作——標準損益表、反向 DCF 頁、README 白話列（本資料夾 v037_post.py；只新增，既有數值格不變） ----------------
if V36 and not OVR:
    import v037_post  # noqa: E402
    print(v037_post.apply(wb, os.path.dirname(os.path.abspath(__file__))))
# ---------------- 三層協調試作（2026-11-14；規則 v1.1 C4、版面規格 v1.3 I 節）：In 頁 Z 節（兩讀數 GW、對帳中旗標）＋Coord 頁（兩讀數目標價；只新增） ----------------
_CO = CO.write_inputs(wb, SIL)
if V36 and not OVR:
    print("coord_post：", CO.write_sheet(wb, _CO)["RC"])
    _dn, _dc, _dl = CO.delete_wta(wb); print("delete_wta：清空", _dn, "格", _dc, "殘留引用", _dl); assert not _dl, _dl
    print("relabel：", CO.relabel(wb), "格（只改文字）")
    print(CO.stamp(wb))
    import px1113_post  # noqa: E402
    print(px1113_post.apply(wb, "v0.3.11",
        "v0.3.11（2026-11-16）：現價與同業報價改 2026-11-13 收盤（工作單 px1113；Yahoo Finance 日線收盤，markets/invest_map/data/closes_20261020_20261113.csv）。現價 181.60 → 162.85；同業前瞻 P/E 中位數 16.93 → 19.95（AMD 36.12→47.70、Broadcom 16.76→19.95、Marvell 23.66→27.77、台積電 ADR 16.58→18.72、Qualcomm 16.93→18.63；新倍數＝v0.3.10 倍數 × 11-13 收盤 ÷ 11-05 收盤，共識 EPS 不變）；加權目標價 248.46（上檔 +36.8%，買進）→ 283.32（上檔 +74.0%，強力買進）；股價基準日與資料截止日改 2026-11-13（目標時點＝現價日＋12 個月隨之後移）。共識 EPS、rf、β、ERP、情境權重與營運假設不變；市值計 WACC 權重隨現價重算；Sens、Coord 快照已重跑。Recon F 節「評等升一級」邊界：上檔空間已超過 +50%（最高級距）時無升一級邊界，原公式回 #N/A，改顯示「不適用」（Recon!B44、B47–B49、D47–D49 與 README 失效條件 (3) 加 ISNUMBER 判斷；其他公式不變）。"))
    print(px1113_post.apply(wb, "v0.3.12",
        "v0.3.12（2026-11-18）：Siliconomics v0.21（2027 年 NVIDIA 顆數改自建估計 613 萬封裝，區間 400–839 萬，2027 年 2 月重估；決策 S56、S57）。依 chat 端裁示（條件 (1)「每 GW 金額」含本模型每顆售價），Blackwell、Rubin 的 GPU 模組售價改由每封裝 NVIDIA 資料中心營收（Siliconomics SIF_ppr_bw 43／50／55、SIF_ppr_rb 95.9／114.08／139.3 千美元，NVIDIA 認列口徑，含網通）倒推：模組價＝每封裝營收 − CPU − LPDDR − k_tray × 匣級加價 − 每封裝網通營收（網通另列，不重複計入）；Rubin Ultra 維持對 Rubin 的結構比。原橋接表模組價 40.4／55 留在 In 頁說明欄。k_rec 隨之依 FY2027 錨點重算。不使用 NVIDIA FY2027 第三季實績。"))
if V36 and not OVR:
    import v0313_post  # noqa: E402  v0.3.13（2026-11-21）：供應承諾對採購恆等式（Recon I 節；只新增）
    print(v0313_post.apply(wb))
    import px1120_post  # noqa: E402  v0.3.14（2026-11-21）：現價與同業報價改 2026-11-20 收盤（工作單 px1120；只追加沿革列）
    print(px1120_post.apply(wb, "v0.3.14", PX1120_NOTE))
    # v0.3.14 同版增補（2026-11-23；外部稽核 G-T05，Andy 同意）：Sens 業務主因表新增執行長異動三組案例（v035_post.ceo_cases；只新增列，基準與目標價不變）
    print(px1120_post.apply(wb, "v0.3.14", "v0.3.14 同版增補（2026-11-23）：敏感度頁「業務主因」表新增執行長異動的三組案例——相對倍數溢價保留比例、情境權重偏保守、治理風險溢酬（折現率加點）。"
                                           "三組設定值都沒有跨公司實證（Assumed），取自 Gemini 試算提案；依已定規則只進敏感度，基準假設、加權目標價與評等不變。"))
    import w3_post  # noqa: E402  外部稽核優化 W3-4（2026-11-23）：執行長異動只進 Sens 與風險登錄（Andy 決定 J1）；Sens 頁末追加快照區塊、README 風險登錄一列，基準不動
    print(w3_post.apply(wb, os.path.dirname(os.path.abspath(__file__))))
    # v0.3.15（2026-11-24；外部稽核優化第三波 W3-4，會改值）：第三季財報滾入＋執行長異動區塊。沿革列放最後（gen_html_json.py 檢查最後一列的版號）
    print(px1120_post.apply(wb, "v0.3.15", "v0.3.15（2026-11-24）：FY2027 第三季財報滾入（外部稽核優化 W3-4）。Q 頁第三季由公司指引改為實績（營收 115.844 十億美元，原指引中點 108.0），"
                                           "第四季由假設改為公司指引中點（營收 130.0、毛利率 71.5%、營業費用 11.0）；Stub 期已宣告股息由一次改兩次。資產負債表項目仍用 2026-07-26 的 10-Q（第三季 10-Q 申報後再更新）。"
                                           "加權目標價 300.62 → 316.02、上檔空間 +139.5% → +151.8%、評等強力買進不變；DCF 目標價 130.32 → 136.48、Comparable（相對倍數調整後）470.93 → 495.57；"
                                           "FY2027 EPS 9.06 → 9.50。現價與同業報價不變（2026-11-20 收盤）。"
                                           "另：敏感度頁末新增「執行長異動敏感度」（三案同時成立的整本重算、各案評等、檢驗指標），README 風險登錄新增「執行長異動」一列；基準不因此改變。"))
    # v0.3.16（2026-11-25）：Coord F3 的 C0（實績）判定納入第三季（Andy 2026-11-25 解除規則 C10 的樣本外保留）。目標價不變
    print(px1120_post.apply(wb, "v0.3.16", "v0.3.16（2026-11-25）：Coord 頁 F3 的 C0（實績）判定納入 FY2027 第三季資料中心營收實績 107.6（Andy 2026-11-25 解除三層基準協調規則 C10 的樣本外保留並指示納入）。"
                                           "已公布月數 6 → 9；主讀數（累計實績對層級同期間換算）差距 −31.1% → −23.9%，仍超過 ±15%；第二讀數（最近一季 × 4 對層級全年）由 Q2 改 Q3，差距 −25.3% → −9.7%，在門檻內；"
                                           "判定由「對帳中」改為「時差邊界（參考）」，對帳中項目數 1 → 0。兩讀數的定義沒有改。第二讀數改用較晚的一季後差距偏小（成長年度裡最近一季年化高於全年平均），讀法見 Coord 頁 F3。"
                                           "Siliconomics 的公司錨點（375.46）與它自己的 C0 判定還沒有納入第三季，與本頁不同步。加權目標價 316.02、上檔空間、評等與所有估值數字不變。"))
if V36 and not OVR:   # v0.4（2026-12-24）：FY2028 起不再全額延續 FY2027 校準缺口（見 README.md v0.4）
    print(px1120_post.apply(wb, "v0.4", "v0.4（2026-12-24）：營收校準係數改用公司自己的數據判斷。原本把 FY2027 的校準缺口（係數 0.805）全額延續到 FY2028 之後，FY2028 營收只比第四季指引年化多約 6%（公司過去三年這個比率是 1.37～1.56 倍）。"
                                           "改為 FY2028 係數 1.0（區間 0.805～1.10）；FY2029 起情境 A 0.9、情境 B 與 C 1.0，標籤 Assumed。同時把情境 B、C 的 NVIDIA 顆數係數由全產業平均（2028 年 0.65、2029 年 0.56）降為 0.56、0.48：Broadcom 等三檔已假設自研晶片維持 2027 年電力比重，總量不變時 NVIDIA 要用同一假設。同業倍數改用 12 月的前瞻盈餘；同業法的盈餘年度與 DCF 對齊到 2027 年 12 月。依據：上游 2027 年顆數與每封裝售價已改自建估計與 NVIDIA 認列口徑，再乘 0.805 是重複下修；採購承諾可支撐的 FY2028 營收也在這個範圍。"
                                           "公司 FY2028 成長說法由約 70% 更新為約 75%（第三季法說逐字稿；只作對照，不拿來反推基準）。目標價前後值見 README.md 與 Val 頁。"))
if V36 and not OVR:   # v0.5（2026-12-28）：同業比較倍數改為與同業相同（係數 1）；說明文字與沿革
    import v05_post  # noqa: E402
    print(v05_post.apply(wb, os.path.dirname(os.path.abspath(__file__))))
import os as _o2, sys as _s2; _s2.path.insert(0, _o2.path.join(_o2.path.dirname(_o2.path.dirname(_o2.path.abspath(__file__))), "tools")); import text_fix as _tfx; print(_tfx.apply(wb, _o2.path.dirname(_o2.path.abspath(__file__))))  # 說明文字共用修正（Gemini G-A01R2 第 12–17 批）
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__))); import peer_eps as _pe; _pe.apply(wb)   # 同業前瞻 P/E 改用未來 12 個月共識每股盈餘（data/peer_eps.csv）
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "nvidia")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("NV_ROWMAP"):   # 除錯用：輸出列號對照（供撰寫 html.json）；CI 不設此變數
    import json
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "VAL": {f"{k[0]}|{k[1]}": v for k, v in VAL.items()}, "SHR": {s: {str(k): v for k, v in R.items()} for s, R in SHR.items()}, "CHK": CHK_ROW, "KROW": K_ROW, "SENSN": SENS_N, "PB0": PB0, "RFMT": {str(k): v for k, v in RFMT.items()}, "PFROW": SB[PFCASE]["gm"], "RC_END": rr_}, open(os.environ["NV_ROWMAP"], "w"))
