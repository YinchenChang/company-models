# NEC（6701）個股模型 v0.4（原型 L 按人力計價，套用於 IT Services；Social Infrastructure 另列驅動；命題＋官方營收分部 → 損益表）。金額十億日圓（¥B）；每股日圓；股數百萬股；會計年度 4 月制（FY2027＝2026-04～2027-03）。
# 用法：python3 build_nec.py raw.xlsx [--sens sens.json] [--kreq kreq.json] [--set 鍵=值 ...]；再以 LibreOffice 重算（make_v02.sh）。本版未做先驗。
import sys, os, json, argparse, hashlib, datetime, statistics, importlib.util
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE); sys.path.insert(0, os.path.join(HERE, "..", "..", "tools", "in_layout"))
import facts_nec as FN
ap = argparse.ArgumentParser(); ap.add_argument("out"); ap.add_argument("--sens"); ap.add_argument("--kreq"); ap.add_argument("--set", action="append", default=[])
A = ap.parse_args(); OVR = {k: float(v) for k, v in (s.split("=", 1) for s in A.set)}
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7"); KEY = PatternFill("solid", fgColor="FFF2CC")
VER = "v0.4"; VDATE = "2026-12-29"
# G14：市場輸入一律在建置時讀共用資料檔（不寫死）：現價、rf（software_ai/data/tools/px.py）、同業現價 P/S、歷史相對倍數（方法 v2）。匯率 fx 為公司 1H27 平均匯率（期間平均，維持原定義）。
DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(DATA, "tools", "px.py")); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXC, RFC = PX.close("NEC"), PX.rf("JP")
PXD = datetime.date.fromisoformat(PXC["date"]); RFD = datetime.date.fromisoformat(RFC["date"]); PXS = PXD.isoformat()
PXF = "closes_%s.csv" % PX.DATE; PPF = "peer_ps_%s_nec.json" % PX.DATE; MPF = "market_params_%s.json" % PX.DATE
def _bid():
    h = hashlib.sha256()
    for fn in ["build_nec.py", "facts_nec.py", os.path.join("data", "tokenomics_snapshot_v22.6.json")]: h.update(fn.encode()); h.update(open(os.path.join(HERE, fn), "rb").read())
    return f"nec-{VER}-{h.hexdigest()[:10]}"
BUILD_ID = _bid()
_TKJ = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8")); TK = _TKJ["items"]; TK_VER = _TKJ["source"]["version"]
SENS = json.load(open(A.sens, encoding="utf-8")) if A.sens and os.path.exists(A.sens) else None
wb = openpyxl.Workbook()
def hdr(ws, row, labels, c0=1):
    for j, h in enumerate(labels, c0): c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
YK = ["24", "25", "26", "1H", "2H", 27, 28, 29, 30, 31, 32]
class _C(dict):
    def __missing__(self, k): return k
COL = _C(zip(YK, "CDEFGHIJKLM"))
YH = {"24": "FY2024A", "25": "FY2025A", "26": "FY2026A", "1H": "1H27A", "2H": "2H27E", 27: "FY2027E", 28: "FY2028E", 29: "FY2029E", 30: "FY2030E", 31: "FY2031E", 32: "FY2032E"}
FCOL = "IJKLM"; NOTE_C = 14
def put(ws, r, label, unit, vals, fmt="#,##0.0", note=None, bold=False):
    ws.cell(r, 1, label); ws.cell(r, 2, unit)
    if bold: ws.cell(r, 1).font = BOLD
    for p, v in vals.items():
        c = ws[f"{COL.get(p, p)}{r}"]; c.value = v; c.number_format = fmt
        if isinstance(v, (int, float)): c.font = BLUE
    if note: ws.cell(r, NOTE_C, note)
def head(ws, r, label="項目"):
    hdr(ws, r, [label, "單位"] + [YH[k] for k in YK] + ["說明"])
def widths(ws, a=58):
    ws.column_dimensions["A"].width = a; ws.column_dimensions["B"].width = 10
    for c in "CDEFGHIJKLM": ws.column_dimensions[c].width = 11
    ws.column_dimensions["N"].width = 80
RD = wb.active; RD.title = "README"
IN = wb.create_sheet("In"); HS = wb.create_sheet("Hist"); Q = wb.create_sheet("Q"); TH = wb.create_sheet("Thesis"); PL = wb.create_sheet("PL"); CF = wb.create_sheet("CF")
V = wb.create_sheet("Val"); RV = wb.create_sheet("RevDCF"); RC = wb.create_sheet("Recon"); SE = wb.create_sheet("Sens"); SO = wb.create_sheet("Sources")
G = lambda x: x / 1000.0
SUBS = ["Domestic", "International", "Aerospace／National Security", "Submarine Systems", "Network Infrastructure", "Others"]
SK = {"Domestic": "dom", "International": "intl", "Aerospace／National Security": "aero", "Submarine Systems": "sub", "Network Infrastructure": "net", "Others": "oth"}
# ===================================== Hist（歷史財務；原則第 10 節第 14 條）
HS["A1"] = "Hist — 歷史財務（¥B；每股日圓，分割後口徑；股數百萬股）。年度 C–G＝FY2022A–FY2026A（4 月制，FY2026＝2025-04～2026-03）；H＝1H FY2026（2025-04～09）；I＝1H FY2027（2026-04～09）。新口徑分部（2026-04 起）只有 FY2025 起的重編值。出處與擷取方式見 data/facts_nec.csv（WebFetch 摘要模型轉錄，非逐字人工核對）"
hdr(HS, 3, ["項目", "單位", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A", "1H26A", "1H27A", "標記", "來源", "來源誘因"])
HR = {}; r = 4
def hrow(key, label, unit, vals, fmt="#,##0.000", tag="Verified", src="", inc=""):
    global r
    HR[key] = r; HS.cell(r, 1, label); HS.cell(r, 2, unit)
    for c, v in zip("CDEFGHI", vals):
        if v is not None: x = HS[f"{c}{r}"]; x.value = v; x.number_format = fmt; x.font = BLUE
    HS.cell(r, 10, tag); HS.cell(r, 11, src); HS.cell(r, 12, inc); r += 1
def hsec(t):
    global r
    HS.cell(r, 1, t).font = BOLD; r += 1
hsec("A. 合併損益、現金流與資產負債（決算短信、FY2026 財務報表附註；S&P Global 經 StockAnalysis 補 FY2022–FY2024；IFRS）")
SRC_A = "決算短信 FY2026（2026-04-28）、FY2026 財務報表（FAR）；FY2022–FY2024 與半期為 StockAnalysis（S&P Global）第二來源（見 facts_nec.csv）"
for k, nm, fmt in [("rev", "營收", "#,##0.000"), ("cogs", "營業成本", "#,##0.000"), ("gp", "毛利", "#,##0.000"), ("sga", "販管費", "#,##0.000"), ("oi", "營業利益（IFRS）", "#,##0.000"), ("pbt", "稅前利益", "#,##0.000"),
                   ("tax", "所得稅", "#,##0.000"), ("ni", "歸屬母公司淨利", "#,##0.000"), ("eps", "基本 EPS", "0.00"), ("ocf", "營業活動現金流", "#,##0.000"), ("cx_p", "資本支出：有形資產", "#,##0.000"),
                   ("cx_i", "資本支出：無形資產", "#,##0.000"), ("da", "折舊攤銷（含使用權資產與併購無形資產攤銷）", "#,##0.000"), ("rou", "使用權資產折舊", "#,##0.000"), ("div", "股利支付", "#,##0.000"), ("bb", "庫藏股取得", "#,##0.000"),
                   ("cash", "現金及約當現金（期末）", "#,##0.000"), ("debt", "有利子負債（公司口徑，含租賃負債；期末）", "#,##0.000"), ("lease", "其中：租賃負債（期末）", "#,##0.000"), ("mi", "非控制權益（期末）", "#,##0.000"),
                   ("eqo", "歸屬母公司權益（期末）", "#,##0.000"), ("dps", "每股股利（分割後）", "0"), ("fin_c", "財務費用", "#,##0.000"), ("ngop", "非 GAAP 營業利益（公司定義）", "#,##0.000"),
                   ("sh_iss", "期末發行股數（含庫藏；分割後）", "#,##0.000000"), ("sh_tre", "期末庫藏股", "#,##0.000000")]:
    vals = FN.ANN[k][0]; sc = (lambda x: x) if k in ("eps", "dps") or k.startswith("sh_") else (lambda x: None if x is None else G(x))
    hv = [None, None]
    if k in FN.H1: hv = [None if x is None else sc(x) for x in FN.H1[k]]
    _sa = [y for y, sc_ in zip(("FY2022", "FY2023", "FY2024", "FY2025", "FY2026"), FN.ANN[k][1].split(",")) if sc_.startswith("SA_") and FN.ANN[k][0][("FY2022", "FY2023", "FY2024", "FY2025", "FY2026").index(y)] is not None]
    tag = "Interested-party" if k == "ngop" else ("Derived" if k in ("cogs", "eqo") else ("Derived（" + "、".join(_sa) + "：資料商第二來源，未對法定申報核對；其餘年度 Verified）" if _sa else "Verified"))
    hrow(k, nm, "日圓" if k in ("eps", "dps") else ("百萬股" if k.startswith("sh_") else "¥B"), [sc(x) for x in vals] + hv, fmt, tag, SRC_A,
         "公司定義的非 GAAP 口徑：管理層呈現獲利的誘因" if k == "ngop" else "")
hrow("sh_avg", "加權平均股數（半期；＝歸屬母公司淨利 ÷ EPS，Derived）", "百萬股", [None] * 5 + [round(FN.H1["ni"][0] / FN.H1["eps"][0], 3), round(FN.H1["ni"][1] / FN.H1["eps"][1], 3)], "#,##0.000", "Derived", "決算說明資料與 S&P 季度損益相除")
hsec("B. 新口徑分部：外部客戶營收（2026-04 起；FY2025、FY2026 為公司重編；0.1B 精度）：F＝FY2025、G＝FY2026、H＝1H26、I＝1H27")
HSEG = {}; HSEGOI = {}
for s in SUBS:
    d = FN.SEG[s]; HSEG[s] = r
    hrow("rv_" + SK[s], s, "¥B", [None, None, None] + [d[p][0] for p in ("FY2025", "FY2026", "1H26", "1H27")], "#,##0.0", "Verified", "NEC 報告分部變更公告（2026-07-10）、2Q FY3/27 決算說明資料 p.8–11")
for s in FN.SEG_TOT:
    d = FN.SEG_TOT[s]
    hrow("rt_" + ("its" if s == "IT Services" else "si"), f"公司揭露合計：{s}（對照：子列加總差 ≤ 0.1，四捨五入）", "¥B", [None, None, None] + [d[p][0] for p in ("FY2025", "FY2026", "1H26", "1H27")], "#,##0.0", "Verified", "同上")
hsec("C. 新口徑分部：非 GAAP 營業利益（公司定義；Interested-party；0.1B 精度）")
for s in SUBS:
    d = FN.SEG[s]; HSEGOI[s] = r
    hrow("op_" + SK[s], s, "¥B", [None, None, None] + [d[p][1] for p in ("FY2025", "FY2026", "1H26", "1H27")], "#,##0.0", "Interested-party", "同上", "公司定義的非 GAAP 營業利益：管理層呈現獲利的誘因，口徑由公司定義")
hrow("op_adj", "調整額（公司）", "¥B", [None, None, None] + [FN.SEG_ADJ[p] for p in ("FY2025", "FY2026", "1H26", "1H27")], "#,##0.0", "Interested-party", "同上", "同上")
for s in FN.SEG_TOT:
    d = FN.SEG_TOT[s]
    hrow("ot_" + ("its" if s == "IT Services" else "si"), f"公司揭露合計：{s}（對照）", "¥B", [None, None, None] + [d[p][1] for p in ("FY2025", "FY2026", "1H26", "1H27")], "#,##0.0", "Interested-party", "同上", "同上")
hsec("D. 非 GAAP → IFRS 營業利益調節（決算說明資料 p.25；1H26、1H27；Q2 FY2027 單季另列於 facts）")
HBR = {}
for nm, (b26, b27, bq2) in FN.BRIDGE.items():
    HBR[nm] = r; hrow("br_" + str(len(HBR)), nm, "¥B", [None] * 5 + [b26, b27], "#,##0.0", "Verified", "2Q FY3/27 決算說明資料 p.25")
HBR["q2_ama"] = r; hrow("br_q2ama", "（單季）2Q FY2027 M&A 無形資產攤銷", "¥B", [None] * 6 + [FN.BRIDGE["M&A 無形資產攤銷"][2]], "#,##0.0", "Verified", "2Q FY3/27 決算說明資料 p.25")
hsec("E. 2026-09-30 資產負債表與股數")
HB = {}
for k, nm, v, u in [("cash", "現金及約當現金（2026-09-30）", G(FN.BS27["cash"]), "¥B"), ("debt", "有利子負債（公司口徑，含租賃負債；2026-09-30）", G(FN.BS27["debt"]), "¥B"), ("ta", "總資產（2026-09-30）", G(FN.BS27["ta"]), "¥B"),
                    ("eqo", "歸屬母公司權益（2026-09-30）", G(FN.BS27["eqo"]), "¥B"), ("mi", "非控制權益（2026-09-30；公司半期報告書 80.174）", G(FN.BS27["mi"]), "¥B"),
                    ("lease", "租賃負債（2026-09-30；流動 52.096＋非流動 125.560）", G(FN.BS27["lease"]), "¥B"),
                    ("iss", "發行股數（2026-03-31 封面；2026-09-30 封面值未找到）", FN.BS27["iss"], "百萬股"), ("tre", "庫藏股（2026-03-31 封面；1H FY2027 無庫藏股取得）", FN.BS27["tre"], "百萬股"),
                    ("psu", "PSU 未行使權利（2026-03-31）", FN.OTHER["psu"], "百萬股"), ("rsu", "RSU 未行使權利（2026-03-31）", FN.OTHER["rsu"], "百萬股")]:
    HB[k] = r; hrow("b_" + k, nm, u, [None] * 6 + [v], "#,##0.000000" if u == "百萬股" else "#,##0.000", "Derived" if k == "mi" else "Verified", "2Q FY3/27 決算說明資料 p.27；IRBANK；決算短信封面；FAR 附註 30")
hsec("F. 其他公司揭露（Interested-party）與市場資料")
HO = {}
for k, nm, v, u in [("emp", "連結員工數（IRBANK 彙整；日期未標）", FN.OTHER["emp"], "人"), ("fx", "美元兌日圓平均匯率 1H27", FN.OTHER["fx_usd_h1"], "日圓"), ("blu", "BluStellar 營收 1H27（全公司）", FN.OTHER["blu_1h27"][0], "¥B"),
                    ("bluop", "BluStellar 營業利益 1H27（全公司）", FN.OTHER["blu_1h27"][1], "¥B"), ("blu_its", "BluStellar 營收 1H27（IT Services）", FN.OTHER["blu_its_1h27"][0], "¥B"), ("bluop_its", "BluStellar 營業利益 1H27（IT Services）", FN.OTHER["blu_its_1h27"][1], "¥B")]:
    HO[k] = r; hrow("o_" + k, nm, u, [None] * 6 + [v], "#,##0.00", "Interested-party" if k != "fx" else "Verified", "2Q FY3/27 決算說明資料 p.6、p.24；IRBANK", "公司自揭 KPI（品牌彙整口徑由公司定義；員工數為彙整頁）" if k != "fx" else "")
HS.column_dimensions["A"].width = 60
for c in "CDEFGHI": HS.column_dimensions[c].width = 11
def H_(key, col): return f"Hist!${col}${HR[key]}"
# ===================================== In
IN["A1"] = "In — 輸入（藍字；基準欄 E 進主模型）。金額 ¥B；每股日圓；股數百萬股；4 月制。標記：Verified／Interested-party／Analogy／Assumed／Derived（Analogy、Assumed 給低／高區間）"
IN["A2"] = '="資料截止日 "&TEXT(data_date,"yyyy-mm-dd")&"；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"；評價日 "&TEXT(val_date,"yyyy-mm-dd")&"；目標時點 "&TEXT(tp_date,"yyyy-mm-dd")&"（股價基準日＋12 個月）。黃底＝判斷題。"'
hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "說明", "來源誘因（Interested-party 列）"])
ROWS = []
def sec(t): ROWS.append(("sec", t))
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, item, unit, lo, base, hi, tag, src, note="", judg=False): ROWS.append(_tdb.own_row((key, item, unit, lo, base, hi, tag, src, note, judg), __file__, has_src2=False))
P = FN.OTHER
_RM = json.load(open(os.path.join(DATA, "relmult_hist", "out", "nec.json"), encoding="utf-8")); _G = _RM["sens"]; RM_METHOD = _RM["method_version"].split("（")[0]
_PJ = json.load(open(os.path.join(DATA, "relmult_hist", "out", PPF), encoding="utf-8"))
_PN = _PJ["companies"]["nec"]["groups"]["all"]; _PSQ = _PJ["as_of"]; PSPEERS = []
_stale = {x.split("(")[0]: x.split("(")[1].rstrip(")") for x in _PN["stale"]}
for _k, _v in _PN["peers"].items(): PSPEERS.append((_k, _stale.get(_k, _PSQ), float(_v), PPF))
assert len(PSPEERS) == 6 and abs(statistics.median([x[2] for x in PSPEERS]) - _PN["peer_median_ps"]) < 1e-9
PS_DB = _PN["db_last_quarter"]["median"]; PS_OWN = _PJ["companies"]["nec"]["own_ps"]
sec("A. 日期、現價、股數與資產負債")
inp("data_date", "資料截止日（最晚輸入：現價 %s 收盤）" % PXS, "日期", None, PXD, None, "Derived", "software_ai/data/px/%s（現價 %s 收盤）；財報實績最新為 2026-10-28 決算說明資料（2Q FY2027）" % (PXF, PXS))
inp("px_date", "股價基準日（現價日）", "日期", None, PXD, None, "Verified", "software_ai/data/px/%s 代號 NEC（Yahoo Finance 6701.T 日線收盤；全批統一，G14）" % PXF, "逾期檢查見 README 頁")
inp("val_date", "評價日（最近一季資產負債表日）", "日期", None, datetime.date(2026, 9, 30), None, "Verified", "2026-10-28 決算說明資料 p.27")
inp("work_date", "工作日（本版製作日；逾期判斷基準）", "日期", None, datetime.date(2026, 12, 29), None, "Derived", "v0.4 製作日")
inp("rf_date", "無風險利率資料日（財務省 10 年期國債）", "日期", None, RFD, None, "Verified", "software_ai/data/%s px.rf(\"JP\")：日本財務省 JGB 利率 CSV 10 年欄（%s；早現價日 1 個交易日；全批統一，G14）" % (MPF, RFD.isoformat()))
inp("sbc_r", "股票薪酬占營收（非 GAAP 調節表 1H27 股票薪酬 ÷ 1H27 營收；DCF 加回對照用）", "%", None, f"={H_('br_4','I')}/{H_('rev','I')}", None, "Derived", "決算說明資料 p.25；FAR 附註 30（FY2026 PSU＋RSU 費用 3.127 十億日圓）", "只作對照，不進模型；EBIT（IFRS）已扣股票薪酬")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "原則第 10 節第 26 條")
inp("px", "現價（%s 收盤，日圓）" % PXS, "日圓", None, P["px"], None, "Verified", "software_ai/data/px/%s 代號 NEC（Yahoo Finance 6701.T 日線收盤，未還原股利；單一來源）" % PXF, "v0.1 現價 4,659（2026-11-27，Traders Web）；本版改讀全批統一資料檔")
inp("sh_sep", "流通股數（發行 1,364.249315 − 庫藏 34.494151；2026-09-30）", "百萬股", None, 1329.755164, None, "Verified", "NEC 2026-12-15 公開收購結果公告 https://jpn.nec.com/press/202612/images/1501-01-01.pdf（不含庫藏股的已發行股數，2026-09-30）")
inp("tob_sh", "公開收購買回的自家股票（2026-12-15 公告結果）", "百萬股", 0, 32.559037, None, "Verified", "同上：取得股份總數 32,559,037 股", "低＝0（公告前的口徑）；是否註銷未公告，流通股數已減少")
inp("tob_yen", "公開收購買回單價（日圓）", "日圓", None, 3462, None, "Verified", "同上：每股 3,462 日圓；總額 112,719,386,094 日圓", "2027-01-07 開始交割；評價日 2026-09-30 的現金以交割後計")
inp("sh_out", "流通股數（2026-09-30 流通股 − 公開收購買回）", "百萬股", None, "=sh_sep-tob_sh", None, "Derived", "NEC 2026-12-15 公告", "1H FY2027 現金流無庫藏股取得、庫藏股帳面僅差 0.006 十億日圓（2026-06-30 對 03-31，員工持股）；ASR、可轉債無")
inp("dil_sh", "稀釋證券：RSU、PSU（基準 0，已含在信託持股；高案＝RSU＋PSU 全額，G12-1）", "百萬股", None, 0, f"={H_('b_psu','I')}+{H_('b_rsu','I')}", "Derived", "基準 0：流通股數 1,329.755 百萬股已含股份交付信託持有的 2.321 百萬股，RSU 由信託支付，再加會重複；半期報告書附註 12 的稀釋調整為 0。FAR 附註 30（2026-03-31 RSU 413,129；PSU 2,214,215 為績效型、現金與股票混合給付，無達標機率證據）", "G2-4：選擇權無（附註未見）；高＝PSU 2.214215＋RSU 0.413129 全額（PSU 全數以股票交付且全數達標的上界，偏保守）")
inp("cash_0", "現金及約當現金（2026-09-30，扣公開收購買回款）", "¥B", None, f"={H_('b_cash','I')}-tob_sh*tob_yen/1000", None, "Derived", "2Q FY3/27 決算說明資料 p.27；NEC 2026-12-15 公告", "期末現金 435.790 扣公開收購 112.719（股數與現金同時調整）")
inp("debt_0", "有利子負債（2026-09-30；公司口徑，含 IFRS 16 租賃負債）", "¥B", None, f"={H_('b_debt','I')}", None, "Verified", "決算說明資料 p.27；IRBANK", "含 CSG 收購（2026-05 併入）的融資")
inp("lease_x", "其中租賃負債（自有利子負債扣除；租賃作營業成本口徑，G2-5）", "¥B", 0, f"={H_('b_lease','I')}", None, "Derived", "NEC 第 2 季半期報告書（EDINET S100ZALL，2026-11）p.14：流動 52.096＋非流動 125.560＝177.656 十億日圓", "低＝不扣除（租賃全數視為債務，較保守）；使用權資產折舊已在營業利益內")
inp("lease_ir", "租賃利息 ÷ 租賃負債（FY2026 租賃利息 4.3 ÷ 期初期末平均租賃負債 169.4）", "%", 0.02, "=4.3/AVERAGE(176.631,162.142)", 0.04, "Derived", "NEC FY2026 連結財務報表（IFRS）附註：租賃利息 4.3 十億日圓；租賃負債 176.631（FY2025 期末）、162.142（FY2026 期末）", "租賃作營業成本：使用權資產折舊已在營業利益內，利息不在，故預測期與終值都另扣；低高＝Assumed")
inp("nci_cmp", "同業比較是否再扣非控制權益（0＝不扣；1＝v0.2 舊法，扣一次）", "旗標", None, 0, 1, "Derived", "docs/plan/歷史相對倍數_PS與PSG.md 第 5 節第 2 條：市值型 P/S × 合併營收已是母公司股東市值；舊法留作 Sens 對照")
inp("eq_inv", "非營業權益投資：權益法 49.770＋公允價值計入其他綜合損益的股票 147.770（2026-09-30）", "¥B", 158.032, 197.54, None, "Verified", "NEC 第 2 季半期報告書（EDINET S100ZALL，2026-11）資產負債表 p.13、附註 13：權益法投資 49,770、股票 147,770 百萬日圓（上市 40,408、未上市 107,362）", "v0.4 起加回股權價值；低＝打八折（未上市部分的流動性折價，Assumed）；權益法損益不在 FCFF 內")
inp("div_acc", "已除權未付的中間股利（每股 20 日圓；2026-12-01 支付）", "¥B", None, 26.595, None, "Verified", "NEC 第 2 季半期報告書（EDINET S100ZALL，2026-11）附註 8 p.27", "現價已不含這筆股利，9-30 現金還沒付，要扣掉")
inp("mi_0", "非控制權益（2026-09-30）", "¥B", None, f"={H_('b_mi','I')}", None, "Derived", "決算說明資料 p.27（總權益 − 歸屬母公司權益）", "NEC 於 2025 年起收購子公司少數股東權益（非控制權益 FY2022 273.1 → FY2026 85.3 十億日圓）；非控制權益只扣一次")
inp("fx", "美元兌日圓（1H27 公司平均匯率）", "日圓", 135, P["fx_usd_h1"], 175, "Verified", "決算說明資料 p.6（1H27 159.75；公司全年假設 155）", "只用於把 Tokenomics 美元推論成本換成日圓")
sec("B. 營收：AI 前基準（量 × 價）與分部")
inp("h2_pers", "2H27 年增相對 1H27 年增的延續比例（各子列）", "比例", 0.4, 0.75, 1.0, "Assumed", "判斷；1H27 年增 Domestic +0.8%、International +53.1%（含 CSG 自 2026-05 併入）、Aerospace／NS +19.3%、Submarine +80.1%", "中點；Recon 顯示 FY2027E 與公司指引的差距，不用指引反推", judg=True)
_M2H = f"((%s-%s)*(1+h2_pers*(%s/%s-1)))" % (H_('rv_dom','G'), H_('rv_dom','H'), H_('rv_dom','I'), H_('rv_dom','H'))
_GD = FN.OTHER["guid_sub27"]["Domestic"][0]
inp("dom_2h_dn", "Domestic 2H27 營收較基準（延續比例推算值）下移的比例（基準 0；之後各年自 FY2027E 鏈接，下移延續）", "%", f"=100/{_M2H}", 0.0, f"=1-({_GD}-{H_('rv_dom','I')})/{_M2H}", "Assumed", "低＝2H27 扣 100 十億日圓（媒體報導：公司指引內含營收 100、營業利益 30 十億日圓的零件短缺與總體風險備抵，https://news.mynavi.jp/techplus/article/20261029-5216447/ ；Interested-party）；高＝2H27 取公司指引隱含值（FY2027 指引 2,175.0 − 1H27 實績 1,020.7；Interested-party）", "指引隱含 2H 年減約 10%；基準維持 0：指引內含上述風險備抵，且 2Q 國內 IT 實質接單年增約 4%（https://cloud.watch.impress.co.jp/docs/news/2152031.html ），不支持把隱含的下半年年減約 10% 當作最可能情形；兩案皆為 Sens 案：下移從 2H27 進入 FY2027E，FY2028 起以 FY2027E 為基期成長，故下移延續到其後各年（非單年）", judg=True)
inp("pg", "Domestic 每小時單價年增（工資與組合；AI 前）", "%", 0.0, 0.015, 0.03, "Assumed", "判斷；公司未揭露單價趨勢（未找到）")
inp("gv_28", "Domestic AI 前需求量年增 FY2028", "%", -0.02, 0.005, 0.02, "Assumed", "判斷；FY2026 Domestic 營收年增 +2.1%、1H27 +0.8%（公司：前一年消防防災與地方政府系統標準化特需的反動；事業移轉；Interested-party）", "", judg=True)
inp("gv_32", "Domestic AI 前需求量年增 FY2032（線性收斂）", "%", 0.0, 0.01, 0.02, "Assumed", "判斷")
inp("gi_28", "International 營收年增 FY2028（FY2027 含 CSG 併入的基期效果已在 2H27E；此為併入後的年增）", "%", 0.0, 0.03, 0.06, "Assumed", "判斷；FY2026 International +2.9%（不含 CSG）；CSG 年營收規模公司指引約 170 十億日圓（11 個月；Interested-party，不作基準）", "CSG 為軟體／BSS（非人力計價），原型 L 恆等式對其為近似；CSG 營收未單獨揭露於本模型", judg=True)
inp("gi_32", "International 營收年增 FY2032", "%", 0.02, 0.04, 0.06, "Assumed", "判斷")
inp("ag_28", "Aerospace／National Security 營收年增 FY2028（FY2026 +27.1%、1H27 +19.3%）", "%", 0.03, 0.08, 0.15, "Assumed", "判斷；防衛預算與訂單屬政策與合約驅動，公司指引 FY2027 555 十億日圓僅作對照（Interested-party）", "", judg=True)
inp("ag_32", "Aerospace／National Security 營收年增 FY2032", "%", 0.02, 0.05, 0.08, "Assumed", "判斷")
inp("sg_28", "Submarine Systems 營收年增 FY2028（FY2026 +46%、1H27 +80%；基期小）", "%", 0.0, 0.10, 0.25, "Assumed", "判斷；公司：Petal 海纜訂單（2026-09-22，金額未揭露）", "", judg=True)
inp("sg_32", "Submarine Systems 營收年增 FY2032", "%", 0.0, 0.05, 0.10, "Assumed", "判斷")
inp("ng_g", "Network Infrastructure 營收年增（FY2026 −16.6%、1H27 −3.8%；全期持平）", "%", -0.08, -0.03, 0.02, "Assumed", "判斷")
inp("og_g", "Others 營收年增（全期持平）", "%", -0.05, 0.0, 0.05, "Assumed", "判斷；FY2026 +5.2%、1H27 +14.4%")
sec("C. 命題：交付人員恆等式與 AI（原型 L；變數同 unit_economics；套用於 IT Services＝Domestic＋International）")
inp("util", "利用率（計費工時 ÷ 工時）", "比例", 0.72, 0.80, 0.85, "Assumed", "公司未揭露數值利用率；類比日本 SI 慣例", "只影響隱含人數與節省人力的換算", judg=True)
inp("hrs_y", "每人年工時", "小時", 1800, 1900, 2000, "Assumed", "判斷")
inp("rate0", "FY2027 每計費小時單價（AI 前；IT Services 平均，含維運、外包、設備與軟體組合）", "日圓", 16000, 22000, 30000, "Analogy", "類比日本 SI 人月單價；NEC 未揭露。由恆等式推隱含人數，並與連結員工數 101,800（Interested-party，含非 IT 員工）對照於 Recon", "G2-1：NEC 未揭露 token 量或代理任務量，無法以揭露校準每任務 token；IT Services 含設備、維運與軟體，單價高於純開發", judg=True)
inp("c_head", "每名交付人員年成本（員工＋外包，¥M）", "¥M", 8.0, 10.0, 12.0, "Assumed", "判斷；人事費用拆分未於決算短信揭露（未找到）")
inp("sav_r", "自動化省下人力的成本實現率（外包可彈性、員工難削減）", "比例", 0.5, 0.7, 0.9, "Assumed", "判斷")
inp("proj_m", "AI 新專案營業利益率（類比 BluStellar：1H27 營業利益 ÷ 營收＝54.5 ÷ 358.3＝15.2%，IT Services 口徑，Interested-party）", "%", 0.10, 0.15, 0.20, "Analogy", "決算說明資料 p.24（公司自揭品牌 KPI，非獨立產品線）；公司整體非 GAAP 營業利益率 1H27 10.7%、IT Services 12.1%")
inp("auto_A", "情境 A：AI 增量自動化比例（FY2032 相對 FY2027，計費工時被取代的比例）", "比例", None, 0.30, None, "Assumed", "判斷；公司：2030 年前培養 30,000 名 AI-native 工程師（Interested-party，Q&A 摘要）")
inp("auto_B", "情境 B：AI 增量自動化比例", "比例", None, 0.25, None, "Assumed", "同上")
inp("auto_C", "情境 C：AI 增量自動化比例", "比例", None, 0.25, None, "Assumed", "同上")
inp("ret_A", "情境 A：價格保留率（客戶不分享生產力的比例）", "比例", None, 0.85, None, "Assumed", "判斷；1H27 Domestic 營業利益 +19.6%（營收 +0.8%；公司歸因於事業組合與 BluStellar，Interested-party）")
inp("ret_B", "情境 B：價格保留率", "比例", None, 0.70, None, "Assumed", "判斷")
inp("ret_C", "情境 C：價格保留率（客戶要求分享，改採結果計價）", "比例", None, 0.50, None, "Assumed", "判斷")
inp("proj_A", "情境 A：AI 新專案營收占 AI 前基準的比例（FY2032）", "比例", None, 0.05, None, "Assumed", "判斷；BluStellar 營收 1H27 388.8 十億日圓（+26.8%；Interested-party，品牌彙整口徑，非增量）")
inp("proj_B", "情境 B：AI 新專案營收比例", "比例", None, 0.03, None, "Assumed", "判斷")
inp("proj_C", "情境 C：AI 新專案營收比例", "比例", None, 0.015, None, "Assumed", "判斷")
inp("inf_mult", "代理額外推論倍數（重試、工具呼叫、審查）", "倍", 1, 5, 50, "Assumed", "判斷；Tokenomics 為單次任務嘗試的 token", "G2-1：未揭露，標 Assumed")
inp("tk_tier", "模型層級（1＝Terra、2＝Sol、3＝Astra；選哪層價格屬 Analogy）", "層級", 1, 2, 3, "Analogy", "Tokenomics v22.6 IF_Price*／IF_TaskSucc*（Thesis 頁）；市場價，非全成本", "G2-1、2：價格層級為類比")
sec("D. 分部利益（非 GAAP；最近實績起點：2H 利益率＝2H26 利益率＋延續比例 ×（1H27 − 1H26 利益率變化）；FY2028 起持平於 FY2027E；原則第 10 節第 35 條、G2-3）")
inp("mpers", "利益率改善的 2H 延續比例（1H27 相對 1H26 的利益率變化在 2H27 延續多少）", "比例", 0.0, 0.5, 1.0, "Assumed", "判斷；公司 2H 指引隱含值只作 Recon 對照（Interested-party）", "低＝2H 利益率等於 2H26 實績", judg=True)
inp("adj_oi", "調整額（公司層級；年）：1H27 實績年化", "¥B", -54.0, f"=2*{H_('op_adj','I')}", -20.2, "Derived", "決算說明資料 p.7；低＝公司指引全年 −54.0（含約 30 十億日圓備抵，Interested-party）、高＝FY2026 實績 −20.2")
sec("E. 非 GAAP → IFRS 調節、損益以下、現金流與股東回饋")
inp("ama_y", "M&A 無形資產攤銷（年；2Q FY2027 單季 5.8 × 4）", "¥B", 20.0, f"=4*{H_('br_q2ama','I')}", 40.0, "Derived", "決算說明資料 p.25；CSG 收購價購分攤（PPA）金額未找到", "高＝CSG 無形資產攤銷可能使攤銷倍增（Assumed）", judg=True)
inp("sbc_y", "股票薪酬（非 GAAP 調節項；年＝1H27 × 2）", "¥B", 3.1, f"=2*{H_('br_4','I')}", 8.0, "Derived", "決算說明資料 p.25；FY2026 附註 30 PSU＋RSU 費用 3.127", "低＝FY2026 費用")
inp("mna_2h", "M&A 相關費用（2H27；一次性）", "¥B", 0.0, 0.0, 8.0, "Assumed", "1H27 7.7（CSG）；2H 無已知交割", "")
inp("str_2h", "結構改革與減損（2H27；一次性）", "¥B", 0.0, 0.0, 15.0, "Assumed", "1H27 23.0；公司稱 2H 無大額追加風險（Interested-party，Q&A）", "")
inp("oth_2h", "其他一次性調節項（2H27；正值＝費用，負值＝利益；土地、事業處分等）", "¥B", -4.6, 0.0, 4.6, "Assumed", "1H27 實績 −2.3（作參照）；2H 不預估：低＝1H27 的 2 倍利益（−4.6）、高＝對稱費用（+4.6）", "只影響 IFRS 營業利益（非 GAAP 營業利益不變）")
inp("fin_net", "財務收益淨額＋持分法損益（年；1H27 稅前 − 營業利益 × 2）", "¥B", -20.0, f"=2*({H_('pbt','I')}-{H_('oi','I')})", 5.0, "Derived", "KB（稅前利益 142.2）；FY2026 +38.3 含一次性金融收益，FY2025 −16.7", "低高＝Assumed；債務增加（CSG）使利息負擔上升")
inp("tax", "稅率（FY2025、FY2026 有效稅率平均）", "%", 0.23, f"=AVERAGE({H_('tax','F')}/{H_('pbt','F')},{H_('tax','G')}/{H_('pbt','G')})", 0.315, "Derived", "FAR 附註 12：有效稅率 23.0%（FY2025）、31.4%（FY2026），法定 30.5%", "低高＝兩年區間；1H27 稅額未取得")
inp("mi_r", "非控制權益占當期利益比（FY2026）", "%", 0.005, f"=1-{H_('ni','G')}/({H_('pbt','G')}-{H_('tax','G')})", 0.05, "Derived", "TS26 p.4；FY2025 5.1%（非控制權益已因收購少數股權縮小）", "低高＝Assumed")
inp("opx_r", "營業費用率（含其他損益淨額；最近四季：(毛利 − 營業利益) ÷ 營收，只用於標準損益表拆分，不影響營業利益）", "%", None, f"=(({H_('gp','G')}-{H_('gp','H')}+{H_('gp','I')})-({H_('oi','G')}-{H_('oi','H')}+{H_('oi','I')}))/({H_('rev','G')}-{H_('rev','H')}+{H_('rev','I')})", None, "Derived", "TS26、決算說明資料；TTM", "G2-3：基準持平")
inp("payout", "配息率（占歸屬母公司淨利；FY2024–FY2026 平均）", "%", 0.15, f"=AVERAGE({H_('dps','E')}/{H_('eps','E')},{H_('dps','F')}/{H_('eps','F')},{H_('dps','G')}/{H_('eps','G')})", 0.30, "Derived", "TS26；公司 FY2026 有價證券報告書 p.54 有配息政策說明，未採用其文字作參數（FY2027 指引 40 日圓僅作 Recon 對照）", "低高＝Assumed", judg=True)
inp("bb_27", "FY2027 上半期庫藏股取得（現金流無庫藏股取得）", "¥B", None, f"={H_('bb','I')}", None, "Verified", "S&P 季度現金流（1Q、2Q FY2027 皆無）")
inp("bb_t", "FY2028 起每年庫藏股", "¥B", 0, 0, 30, "Assumed", "FY2026 27.3、其餘年度近 0 或 30.5（FY2023）；公司政策未取得", "", judg=True)
inp("bb_pg", "庫藏股買進價年漲幅（自現價）", "%", 0.0, 0.04, 0.08, "Assumed", "判斷")
inp("capex_r", "資本支出（現金，有形＋無形）÷ 營收（FY2022–FY2026 五年合計比）", "%", 0.020, f"=SUM({H_('cx_p','C')}:{H_('cx_p','G')},{H_('cx_i','C')}:{H_('cx_i','G')})/SUM({H_('rev','C')}:{H_('rev','G')})", 0.044, "Derived", "決算短信、S&P 現金流；FY2026 2.6%、FY2025 4.4%（資料中心取得）", "G3-1：歷年波動大，以五年合計比為基準；低高＝FY2026 與 FY2025 區間（Assumed）", judg=True)
inp("da_r", "折舊攤銷（不含使用權資產）÷ 營收（FY2026：(154.502 − 59.407) ÷ 營收）", "%", 0.022, f"=({H_('da','G')}-{H_('rou','G')})/{H_('rev','G')}", 0.030, "Derived", "TS26 現金流；FAR 附註 32（使用權資產折舊 59.407）", "使用權資產折舊視為營業費用（租賃作營業成本口徑），與淨債務不含租賃一致；低高＝Assumed")
inp("wc_k", "營運資金增加 ÷ 營收增量（FY2023–FY2026 營運資金變動合計 ÷ FY2022→FY2026 營收增量）", "比例", 0.20, f"=(170.385+54.717+33.242-21.24)/({H_('rev','G')}-{H_('rev','C')})", 0.60, "Derived", "S&P 現金流（營運資金變動：FY2023 −170.4、FY2024 −54.7、FY2025 −33.2、FY2026 +21.2；二手來源，現金流量表明細未取得）", "規格要求歷史比率；FY2026 為淨釋放，區間涵蓋", judg=True)
sec("F. 折現率與目標價規則")
inp("rf", "無風險利率（日本 10 年期國債，%s）" % RFD.isoformat(), "%", RFC["value"] - 0.01, P["rf"], RFC["value"] + 0.01, RFC["tag"], "software_ai/data/%s px.rf(\"JP\")：%s" % (MPF, RFC["source"].split(" https")[0]), "低高＝±1pt（Assumed）；v0.1 為 2.704%（財務省，2026-11-26）")
inp("beta_raw", "NEC 原始 β（5 年，StockAnalysis 統計頁；來源 1）", "倍", None, P["beta_raw"], None, "Verified", "StockAnalysis 統計頁 2026-11-15（0.32）", "非自算產業 β（自算產業β文件無資訊服務組）")
inp("beta_raw2", "NEC 原始 β（5 年月 β，Yahoo；來源 2；頁面日期不明，照寫）", "倍", None, P["beta_raw2"], None, "Verified", "Yahoo 統計頁 5Y 月 β 0.34（獨立核對提供；頁面日期不明）", "兩來源皆為資料商迴歸值（兩條路徑，彼此獨立性未驗：同為 5 年報酬迴歸，基準指數可能不同）")
inp("beta_peer", "同業參照：富士通（6702）原始 β（5 年）", "倍", None, P["beta_peer"], None, "Analogy", "獨立核對提供的富士通 β 0.74（資料商與頁面日期未標；本版未自行重取）", "只作 β 高案參照，不進基準；NEC 本身的兩個來源為 0.32、0.34")
inp("beta", "β（兩來源各自 Blume 調整〔0.67×原始＋0.33〕後取中位；兩來源時＝平均）", "倍", "=MEDIAN(0.67*beta_raw+0.33,0.67*beta_raw2+0.33)-0.3", "=MEDIAN(0.67*beta_raw+0.33,0.67*beta_raw2+0.33)", "=0.67*beta_peer+0.33", "Derived", "docs/plan/自算產業β_20261105.md 的 Blume 規則；低＝基準 −0.3（Analogy）；高＝富士通原始 0.74 經 Blume 調整（0.826；同業參照）。區間涵蓋原始 β 0.32–0.74", "β 偏低使 ke、WACC 偏低；DCF 對此敏感（Sens）；原始 β 高於 Recon 第 11 節反解值時評等翻放空（門檻值見該節）")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "個股 DCF 標準規格第 2 節預設")
inp("kd", "稅前負債成本（FY2026 財務費用 ÷ 平均有利子負債）", "%", 0.015, f"={H_('fin_c','G')}/AVERAGE({H_('debt','F')},{H_('debt','G')})", 0.04, "Derived", "FAR 損益表、資產負債表；含租賃利息 4.3", "低高＝Assumed")
inp("g_tv", "永續成長率上限（實際取 MIN(本值, 10 年期國債殖利率)）", "%", 0.02, 0.03, 0.04, "Assumed", "個股 DCF 標準規格 第 3 節")
inp("ronic_sp", "RONIC − WACC", "pt", 0.0, 0.0, 0.05, "Assumed", "規格預設 RONIC＝WACC")
inp("wacc_adj", "WACC 調整", "pt", None, 0.0, None, "Assumed", "無")
inp("w_dcf", "目標價中 DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節預設各半")
inp("tp_wA", "情境權重 A", "比例", None, 0.25, None, "Assumed", "預設 25／50／25（X4）", judg=True)
inp("tp_wB", "情境權重 B", "比例", None, 0.50, None, "Assumed", "同上", judg=True)
inp("tp_wC", "情境權重 C", "比例", None, 0.25, None, "Assumed", "同上", judg=True)
inp("ps_med", "同業中位 P/S（6 家；%s，市值÷最新 TTM 營收，價格日 %s）" % (PPF, _PSQ), "倍", None, "=MEDIAN(Val!$C$1:$C$2)", None, "Derived", "software_ai/data/relmult_hist/out/%s（價格＝%s；股數與 TTM 營收見 data/px/peer_fundamentals_%s.csv；Derived）；非價格日者逐家列於 Val 並標逾期" % (PPF, PXF, PX.DATE), "Comparable 主腿（G6）：P/S 口徑與 PS／PSG 相對值同口徑")
inp("ps_q", "同業 P/S 目標價格日", "日期", None, datetime.date.fromisoformat(_PSQ), None, "Verified", PPF + " as_of", "非此日者逐家標逾期（Val 與 README）")
inp("ps_db", "同業 P/S 資料庫最近一季中位（2026-06-30）", "倍", None, PS_DB, None, "Derived", "nec.json／" + PPF + " db_last_quarter", "只作對照，不進模型")
inp("ps_own", "NEC 現行 P/S（%s 市值 ÷ TTM 營收；%s own_ps）" % (PXS, PPF), "倍", None, PS_OWN, None, "Derived", "同上", "只作對照：本公司現行相對值＝本值 ÷ 同業中位 P/S")
inp("rm_ps", "歷史相對倍數 PS 讀數（本公司÷同業中位的近 20 季中位）", "倍", None, _RM["ps_reading"], None, "Derived", "nec.json ps_reading", "只用 P/S 讀數的對照（Val 評等對照）；2026-12-24 補 2026-09-30 一季後，PSG 有效點由 11 到 12、剛好達門檻，PSG 讀數 " + f"{_RM['psg_reading']:.2f}" + " 進入基準")
inp("rm_adj", "相對倍數調整係數（歷史相對倍數基準；承重輸入）", "倍", _G["low"], _RM["geo_base"], _G["high"], "Derived", "software_ai/data/relmult_hist/out/nec.json（產生日 " + _RM["generated"] + "；方法 " + RM_METHOD + "）的 geo_base（" + _RM["base_source"] + "）；低高＝sens.low／sens.high", "PS 與 PSG 兩讀數幾何平均（本公司÷同業中位，近 20 個財季；未超出歷史範圍），套用於同口徑的 P/S 主腿；有效點數 PS " + str(_RM["valid_points"]["ps"]) + "／PSG " + str(_RM["valid_points"]["psg"]) + "；NEC 近 5 年 P/S 由 %.2f 倍（%s）升至 %.2f 倍（%s；現行 %.2f 倍），歷史中位數低於現行相對值（歷史相對倍數有結構斷點；見 README 合理性關卡診斷）" % (min(x["company"] for x in _RM["ps_series"]), _RM["ps_series"][0]["q"], _RM["ps_series"][-1]["company"], _RM["ps_series"][-1]["q"], PS_OWN), judg=True)
_rr = [x["rel"] for x in _RM["ps_series"]]; RM_8Q = statistics.median(_rr[-8:])
inp("rm_8q", "歷史相對倍數：最近 8 季中位（本公司÷同業中位；對照，不進基準）", "倍", None, RM_8Q, None, "Derived", "nec.json ps_series 最近 8 季（" + _RM["ps_series"][-8]["q"] + "～" + _RM["ps_series"][-1]["q"] + "）的 rel 中位", "只作對照讀數；rm_adj 為基準（凍結的規格）；最近 8 季較高反映 NEC 相對倍數近年上移")
inp("dps_int", "FY2027 中間股利（已宣告；2026-09-29 除權，現價已不含）", "日圓", None, P["dps_int"], None, "Verified", "株探（2026-10-28 中間期決算：中間股利 20 日圓）", "除權日未逐項核對，依慣例 9 月底")
inp("dps_27g", "FY2027 全年每股股利（公司指引 40 日圓＝中間 20 已宣告＋期末 20）；持有期間股利以此計", "日圓", None, P["guid_dps27"], None, "Interested-party", "決算說明資料 p.13（2026-10-28；中間 20 已宣告，期末 20 為指引）", "只用於 Val 持有期間股利；PL 的 FY2027 DPS 仍為配息率 × EPS（模型值，供收支關卡），Recon 並列兩者")
IN_ROW = {}; r = 4
def isnum(v): return isinstance(v, (int, float)) and not isinstance(v, bool)
for row in ROWS:
    if row[0] == "sec": IN.cell(r, 1, row[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, src, note, judg = row
    if key in OVR: base = OVR[key]
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for j, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            c = IN.cell(r, j, v)
            if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
            c.number_format = "yyyy-mm-dd" if unit == "日期" else ("0.0%" if unit in ("%", "pt") else "#,##0.000")
    IN.cell(r, 7, tag); IN.cell(r, 8, src); IN.cell(r, 9, note)
    if tag == "Interested-party": IN.cell(r, 10, "公司管理層（指引、政策、IR 資料）：維持市場信心與股東回饋的誘因，口徑由公司定義，未經查核")
    if judg:
        for cc in range(1, 10): IN.cell(r, cc).fill = KEY
    dn(key, f"In!$E${r}"); IN_ROW[key] = r; r += 1
IN_LAST = r - 1
for col, w in zip("ABCDEFGHIJ", [14, 70, 10, 10, 11, 10, 16, 80, 70, 50]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"
# ===================================== Q（四季）
Q["A1"] = "Q — 最近四季（¥B；EPS 日圓）。3Q、4Q FY2026 與 2Q FY2027 為累計值相減的 Derived（S&P Global 季度與決算短信）；分部季度未列（新口徑只有半期與年度）。"
Q["A2"] = "核對：四季合計＝TTM（營收 FY2026＋1H27−1H26）。非 GAAP 營業利益為公司定義（Interested-party）。"
hdr(Q, 3, ["項目", "單位", "3Q FY2026", "4Q FY2026", "1Q FY2027", "2Q FY2027", "標記", "來源", "來源誘因"])
QR = {}
qdata = [("營收", "rev", [G(x) for x in FN.QTR["rev"]], "¥B", "Verified", ""),
         ("營業利益（IFRS）", "oi", [G(x) for x in FN.QTR["oi"]], "¥B", "Verified", ""),
         ("歸屬母公司淨利", "ni", [G(x) for x in FN.QTR["ni"]], "¥B", "Verified", ""),
         ("EPS（日圓；分割後）", "eps", list(FN.QTR["eps"]), "日圓", "Verified", ""),
         ("非 GAAP 營業利益（公司定義）", "ngop", list(FN.QTR["ngop"]), "¥B", "Interested-party", "公司定義的非 GAAP 口徑：管理層呈現獲利的誘因")]
for i, (nm, k, v, u, tg, inc) in enumerate(qdata):
    rr = 4 + i; QR[k] = rr; Q.cell(rr, 1, nm); Q.cell(rr, 2, u)
    for j, x in enumerate(v):
        c = Q.cell(rr, 3 + j, x); c.font = BLUE; c.number_format = "#,##0.000"
    Q.cell(rr, 7, tg); Q.cell(rr, 8, "決算短信、StockAnalysis（S&P Global）季度；累計值相減（facts_nec.csv）"); Q.cell(rr, 9, inc)
rr = 10; Q.cell(rr, 1, "核對：四季營收合計 − (FY2026 營收 + 1H27 − 1H26)")
Q.cell(rr, 3, f"=SUM(C4:F4)-({H_('rev','G')}+{H_('rev','I')}-{H_('rev','H')})").number_format = "0.000"; QR["chk"] = rr
Q.column_dimensions["A"].width = 60; Q.column_dimensions["H"].width = 70
# ===================================== Thesis（命題：L 原型單位經濟引擎）
widths(TH)
TH["A1"] = "Thesis — 命題：AI 進入 IT 服務後，每名交付人員年的營收變化＝AI 新專案增量 − 價格侵蝕（客戶分享生產力）− 推論成本；利潤再加自動化省下的人力成本。恆等式：營收（不含 AI 新專案）＝人數 × 利用率 × 每人年工時 × 實現小時單價。變數名稱同 unit_economics；推論成本只讀 Tokenomics v22.6 快照（市場價，不用全成本）。"
TH["A2"] = "範圍：恆等式驅動 IT Services（Domestic＋International）；Social Infrastructure（Aerospace／National Security、Submarine Systems、Network Infrastructure）與 Others 另列成長驅動，無 AI 機制（防衛預算與海纜訂單屬政策與合約驅動），三情境相同。International 含 CSG（軟體／BSS，2026-05 併入），非人力計價，恆等式對其為近似。AI 效果以 FY2027E 為零點，FY2032 到位、線性。"
r = 4; head(TH, r, "Tokenomics 讀值（v22.6 快照）"); r += 1
TKR = {}
def tkrow(key, label, v, unit, name, cell):
    global r
    TKR[key] = r; TH.cell(r, 1, label); TH.cell(r, 2, unit); c = TH.cell(r, 3, v); c.font = BLUE; c.number_format = "#,##0.0000"; TH.cell(r, NOTE_C, f"{name}；{cell}；Derived（Tokenomics 權威值，本頁只讀）"); r += 1
for t_i, t in enumerate(["Terra", "Sol", "Astra"]):
    for k, nm, lab in [("pf", "IF_PriceFresh_", "新鮮輸入"), ("pc", "IF_PriceCached_", "快取輸入"), ("po", "IF_PriceOut_", "輸出")]:
        it = TK[nm + t]; tkrow(f"{k}{t_i+1}", f"{t}｜{lab}市場價（有效）", it["values"], "$/M", nm + t, it.get("cell") or it.get("ref"))
    tkrow(f"s{t_i+1}", f"{t}｜成功率（2 小時任務）", TK["IF_TaskSucc_" + t]["values"][3], "比例", "IF_TaskSucc_" + t + "[4]", "Interface 列（任務長度 2 小時欄）")
tkrow("len", "任務長度（人類完成時間）", TK["IF_TaskLen"]["values"][3], "小時", "IF_TaskLen[4]", "Interface")
tkrow("tf", "每次嘗試新鮮輸入 token（2 小時任務）", TK["IF_TaskTokFresh"]["values"][3], "tok", "IF_TaskTokFresh[4]", "Interface")
tkrow("tc", "每次嘗試快取輸入 token", TK["IF_TaskTokCached"]["values"][3], "tok", "IF_TaskTokCached[4]", "Interface")
tkrow("td", "每次嘗試 decode token", TK["IF_TaskTokDec"]["values"][3], "tok", "IF_TaskTokDec[4]", "Interface")
T = lambda k: f"$C${TKR[k]}"
TH.cell(r, 1, "每次嘗試推論成本（美元；選定層級）"); TH.cell(r, 2, "$"); TH.cell(r, 3, f"=({T('tf')}*CHOOSE(tk_tier,{T('pf1')},{T('pf2')},{T('pf3')})+{T('tc')}*CHOOSE(tk_tier,{T('pc1')},{T('pc2')},{T('pc3')})+{T('td')}*CHOOSE(tk_tier,{T('po1')},{T('po2')},{T('po3')}))/1000000").number_format = "0.00000"; TKR["att"] = r; r += 1
TH.cell(r, 1, "每個成功任務推論成本（日圓；÷成功率 × 代理額外倍數 × 匯率）"); TH.cell(r, 2, "日圓"); TH.cell(r, 3, f"=C{TKR['att']}/CHOOSE(tk_tier,{T('s1')},{T('s2')},{T('s3')})*inf_mult*fx").number_format = "#,##0.00"; TKR["task"] = r; r += 2
head(TH, r, "分部外部營收：AI 前基準（三情境共用；¥B）"); r += 1
TR = {}
TR["t"] = r; put(TH, r, "t（FY2027E＝0）", "年", {27: 0, 28: 1, 29: 2, 30: 3, 31: 4, 32: 5}, "0"); r += 1
def pathrow(key, label, lo, hi):
    global r
    TR[key] = r; put(TH, r, label, "%", {c: f"={lo}+({hi}-{lo})*({c}{TR['t']}-1)/4" for c in FCOL}, "0.0%"); r += 1
pathrow("gv", "Domestic AI 前需求量年增（線性 FY2028→FY2032）", "gv_28", "gv_32")
pathrow("gi", "International 年增（線性）", "gi_28", "gi_32")
pathrow("ga", "Aerospace／National Security 年增（線性）", "ag_28", "ag_32")
pathrow("gs", "Submarine Systems 年增（線性）", "sg_28", "sg_32")
for s in SUBS:
    k = SK[s]; TR["S" + k] = r; vals = {}
    hn, h1, h27, h25 = H_("rv_" + k, "G"), H_("rv_" + k, "H"), H_("rv_" + k, "I"), H_("rv_" + k, "F")
    vals["25"] = f"={h25}"; vals["26"] = f"={hn}"; vals["1H"] = f"={h27}"; vals["2H"] = f"=({hn}-{h1})*(1+h2_pers*({h27}/{h1}-1))" + ("*(1-dom_2h_dn)" if k == "dom" else ""); vals[27] = f"=F{r}+G{r}"
    for i, c in enumerate(FCOL):
        pc = "H" if i == 0 else FCOL[i - 1]
        if k == "dom": vals[c] = f"={pc}{r}*(1+{c}{TR['gv']})*(1+pg)"
        elif k == "intl": vals[c] = f"={pc}{r}*(1+{c}{TR['gi']})"
        elif k == "aero": vals[c] = f"={pc}{r}*(1+{c}{TR['ga']})"
        elif k == "sub": vals[c] = f"={pc}{r}*(1+{c}{TR['gs']})"
        elif k == "net": vals[c] = f"={pc}{r}*(1+ng_g)"
        else: vals[c] = f"={pc}{r}*(1+og_g)"
    put(TH, r, f"AI 前外部營收：{s}", "¥B", vals, "#,##0.000", "FY2025A、FY2026A、1H27A 為公司新口徑重編值；2H27E＝2H26 ×(1＋延續比例 × 1H 年增)×(1−下移比例 dom_2h_dn，基準 0)；FY2024A 新口徑未找到" if k == "dom" else None); r += 1
TR["pool"] = r; put(TH, r, "人力計價分部合計（Domestic＋International；AI 前）", "¥B", {c: f"={c}{TR['Sdom']}+{c}{TR['Sintl']}" for c in ["E", "H"] + list(FCOL)}, "#,##0.000", bold=True); r += 1
TR["P"] = r; put(TH, r, "單價指數（AI 前）", "倍", {27: 1, **{c: f"=(1+pg)^{c}{TR['t']}" for c in FCOL}}, "0.0000"); TH[f"H{r}"] = "=1"; r += 1
TR["pp"] = r; put(TH, r, "AI 前實現小時單價", "日圓", {c: f"=rate0*{c}{TR['P']}" for c in ["H"] + list(FCOL)}, "#,##0"); r += 1
TR["hp"] = r; put(TH, r, "AI 前需求工時", "百萬小時", {c: f"={c}{TR['pool']}*1000/{c}{TR['pp']}" for c in ["H"] + list(FCOL)}, "#,##0.00"); r += 1
TR["Np"] = r; put(TH, r, "AI 前所需交付人員（隱含；上界，因 International 含 CSG 軟體營收）", "人", {c: f"={c}{TR['hp']}*1000000/(util*hrs_y)" for c in ["H"] + list(FCOL)}, "#,##0"); r += 2
# 利益率路徑
TR["mhdr"] = r
hdr(TH, r, ["分部非 GAAP 營業利益率路徑（公司定義）", "單位", "1H26A", "1H27A", "2H26A（Derived）", "2H27E", "FY2027E", "", "", "", "", "", "", "說明"]); r += 1
MR = {}
for s in SUBS:
    k = SK[s]; MR[k] = r; TH.cell(r, 1, f"利益率：{s}"); TH.cell(r, 2, "%")
    o_, v_ = (lambda col: H_("op_" + k, col)), (lambda col: H_("rv_" + k, col))
    TH[f"C{r}"] = f"={o_('H')}/{v_('H')}"; TH[f"D{r}"] = f"={o_('I')}/{v_('I')}"
    TH[f"E{r}"] = f"=({o_('G')}-{o_('H')})/({v_('G')}-{v_('H')})"
    TH[f"F{r}"] = f"=E{r}+mpers*(D{r}-C{r})"
    TH[f"G{r}"] = f"=({o_('I')}+G{TR['S'+k]}*F{r})/H{TR['S'+k]}"
    for c in "CDEFG": TH[f"{c}{r}"].number_format = "0.0%"
    TH.cell(r, NOTE_C, "2H27E 利益率＝2H26 利益率＋延續比例 ×（1H27 − 1H26 利益率變化）（G2-3）；FY2028 起持平於 FY2027E（基準）" if k == "dom" else ("基期小或虧損，利益率波動大" if k in ("sub", "net") else None))
    r += 1
r += 1
SC = {}
for X in "ABC":
    head(TH, r, f"情境 {X}：AI 單位經濟引擎（人力計價分部合計＝Domestic＋International）"); r += 1; E = {}
    def rw(k, label, unit, f, fmt="#,##0.000", note=None, first=27):
        global r
        E[k] = r; put(TH, r, label, unit, {c: f(c) for c in (["H"] if first == 27 else []) + list(FCOL)}, fmt, note); r += 1
    pool, tt = TR["pool"], TR["t"]
    rw("auto", "AI 增量自動化比例", "比例", lambda c: f"=auto_{X}*{c}{tt}/5", "0.0%")
    rw("prj", "AI 新專案營收（增量）", "¥B", lambda c: f"=proj_{X}*{c}{tt}/5*{c}{pool}")
    rw("ero", "價格侵蝕（客戶分享生產力＝AI 前營收 × 自動化 ×（1 − 價格保留率））", "¥B", lambda c: f"={c}{pool}*{c}{E['auto']}*(1-ret_{X})")
    rw("rev", "人力計價分部營收（含 AI 新專案）", "¥B", lambda c: f"={c}{pool}-{c}{E['ero']}+{c}{E['prj']}", note="＝AI 前營收 − 侵蝕 ＋ AI 新專案")
    rw("f", "營收因子（÷ AI 前）", "倍", lambda c: f"={c}{E['rev']}/{c}{pool}", "0.0000")
    rw("bh", "計費工時（AI 後；不含 AI 新專案）", "百萬小時", lambda c: f"={c}{TR['hp']}*(1-{c}{E['auto']})", "#,##0.00")
    rw("pe", "實現每計費小時單價（AI 後）", "日圓", lambda c: f"=({c}{pool}-{c}{E['ero']})*1000/{c}{E['bh']}", "#,##0")
    rw("N", "所需交付人員（AI 後）", "人", lambda c: f"={c}{E['bh']}*1000000/(util*hrs_y)", "#,##0")
    rw("id", "恆等式核對：營收 − 人數 × 利用率 × 工時 × 單價 − AI 新專案（應為 0）", "¥B", lambda c: f"={c}{E['rev']}-{c}{E['prj']}-{c}{E['N']}*util*hrs_y*{c}{E['pe']}/1000000000", "0.000000")
    rw("sav", "省下人力成本（省下人數 × 每人年成本 × 單價指數 × 實現率）", "¥B", lambda c: f"=({c}{TR['Np']}-{c}{E['N']})*c_head*{c}{TR['P']}*sav_r/1000")
    rw("inf", "推論成本（取代工時 ÷ 任務長度 × 每任務成本）", "¥B", lambda c: f"={c}{TR['hp']}*{c}{E['auto']}/{T('len')}*$C${TKR['task']}/1000", "#,##0.0000", "G2-1：NEC 未揭露任務量，任務數由取代工時推得（Derived）；每任務成本 Assumed 倍數")
    rw("net", "AI 淨效果（營收口徑）＝AI 新專案增量 − 價格侵蝕 − 推論成本", "¥B", lambda c: f"={c}{E['prj']}-{c}{E['ero']}-{c}{E['inf']}")
    rw("aiop", "AI 營業利益效果＝−侵蝕 ＋ AI 新專案 × 利益率 ＋ 省下人力 − 推論成本", "¥B", lambda c: f"=-{c}{E['ero']}+{c}{E['prj']}*proj_m+{c}{E['sav']}-{c}{E['inf']}", note="進 PL 分部營業利益（依 AI 前營收比分配給 Domestic、International）")
    rw("be", "損益兩平所需價格保留率（營業利益效果＝0；公式反解）", "比例", lambda c: f'=IF({c}{E["auto"]}>0,1-({c}{E["prj"]}*proj_m+{c}{E["sav"]}-{c}{E["inf"]})/({c}{pool}*{c}{E["auto"]}),"—")', "0.0%")
    rw("ph", "每交付人員：營收（不含 AI 新專案）", "¥M／人", lambda c: f"=({c}{pool}-{c}{E['ero']})*1000/{c}{E['N']}", "#,##0.00")
    rw("pnet", "每交付人員：AI 淨效果（營收口徑）", "¥M／人", lambda c: f"={c}{E['net']}*1000/{c}{E['N']}", "#,##0.000")
    rw("pinf", "每交付人員：推論成本", "¥M／人", lambda c: f"={c}{E['inf']}*1000/{c}{E['N']}", "#,##0.0000")
    SC[X] = E; r += 1
TH.column_dimensions["A"].width = 70
# ===================================== PL
widths(PL)
PL["A1"] = "PL — 分部營收（外部客戶）→ 分部非 GAAP 營業利益 → 非 GAAP→IFRS 調節 → 合併損益（¥B；三情境）。分部＝公司官方報告分部（2026-04 起新口徑；FY2025A、FY2026A、1H 為重編值，FY2024A 分部未找到）；FY2027E＝1H27A＋2H27E。"
PL["A2"] = "公司分部利益為非 GAAP 營業利益（Interested-party，口徑由公司定義）；IFRS 營業利益＝非 GAAP 合計 − M&A 無形資產攤銷 − M&A 費用 − 結構改革與減損 − 股票薪酬 ± 其他。公司揭露 0.1B 精度，加總與合併值差以「四捨五入差」列顯示（歷史＝殘差，預測＝0）。"
PR = {}; r = 4
def hv(k, col): return f"=Hist!{col}{HR[k]}"
for X in "ABC":
    pre = "" if X == "B" else f"情境 {X}｜"
    head(PL, r, f"情境 {X}" + ("（基準）" if X == "B" else "")); hrow_ = r; r += 1; Rr = {"hdr": hrow_}; E = SC[X]
    seg_r = {}
    # 營收列
    IT_r = r; SI_r = r + 3; OT_r = r + 7
    rows_def = [("IT Services", None), ("Domestic", "dom"), ("International", "intl"), ("Social Infrastructure", None), ("Aerospace／National Security", "aero"), ("Submarine Systems", "sub"), ("Network Infrastructure", "net"), ("Others", "oth")]
    for lab, k in rows_def:
        seg_r[lab] = r; vals = {}
        if lab == "IT Services":
            for p in ["25", "26", "1H", "2H", 27] + list(FCOL): vals[p] = f"={COL[p]}{r+1}+{COL[p]}{r+2}"
        elif lab == "Social Infrastructure":
            for p in ["25", "26", "1H", "2H", 27] + list(FCOL): vals[p] = f"=SUM({COL[p]}{r+1}:{COL[p]}{r+3})"
        else:
            for p, hc in (("25", "F"), ("26", "G"), ("1H", "I")): vals[p] = f"=Hist!{hc}{HR['rv_' + k]}"
            vals["2H"] = f"=Thesis!G{TR['S'+k]}"; vals[27] = f"=F{r}+G{r}"
            for c in FCOL: vals[c] = f"=Thesis!{c}{TR['S'+k]}" + (f"*Thesis!{c}{E['f']}" if k in ("dom", "intl") else "")
        nm = lab if X == "B" else pre + lab
        put(PL, r, nm, "¥B", vals, "#,##0.000", ("外部客戶營收；公司新口徑" if lab == "IT Services" else ("產品線（公司固定揭露的分部下列示）" if k else None))); r += 1
    Rr["seg"] = seg_r
    Rr["rnd"] = r
    put(PL, r, ("" if X == "B" else pre) + "四捨五入差（公司揭露 0.1B 精度）", "¥B", {"25": f"=D{r+1}-D{IT_r}-D{SI_r}-D{OT_r}", "26": f"=E{r+1}-E{IT_r}-E{SI_r}-E{OT_r}", "1H": f"=F{r+1}-F{IT_r}-F{SI_r}-F{OT_r}", "2H": 0, 27: f"=F{r}+G{r}", **{c: 0 for c in FCOL}}, "#,##0.000", "歷史＝合併營收 − 分部合計（公司以 0.1B 四捨五入揭露）；預測 0"); r += 1
    Rr["rev"] = r
    vals = {"24": f"=Hist!E{HR['rev']}", "25": f"=Hist!F{HR['rev']}", "26": f"=Hist!G{HR['rev']}", "1H": f"=Hist!I{HR['rev']}"}
    for p in ["2H", 27] + list(FCOL): vals[p] = f"={COL[p]}{IT_r}+{COL[p]}{SI_r}+{COL[p]}{OT_r}+{COL[p]}{Rr['rnd']}"
    put(PL, r, pre + "合併營收", "¥B", vals, "#,##0.000", bold=True); r += 1
    Rr["chk"] = r; put(PL, r, f"檢查：分部合計 − 合併營收（情境 {X}）", "¥B", {p: f"={COL[p]}{IT_r}+{COL[p]}{SI_r}+{COL[p]}{OT_r}+{COL[p]}{Rr['rnd']}-{COL[p]}{Rr['rev']}" for p in ["25", "26", "1H", "2H", 27] + list(FCOL)}, "0.000"); r += 1
    Rr["chk2"] = r; put(PL, r, f"檢查：產品線合計 − 分部（情境 {X}）", "¥B", {p: f"=({COL[p]}{IT_r+1}+{COL[p]}{IT_r+2}-{COL[p]}{IT_r})+(SUM({COL[p]}{SI_r+1}:{COL[p]}{SI_r+3})-{COL[p]}{SI_r})" for p in ["25", "26", "1H", "2H", 27] + list(FCOL)}, "0.000", "IT Services＝Domestic＋International；Social Infrastructure＝三條產品線之和（公式恆等；FY2026A 公司揭露 SI 合計 708.4，子列加總 708.3，差 0.1 屬四捨五入，對照於 Hist 頁）"); r += 1
    put(PL, r, pre + "營收年增率", "%", {p: f"={COL[p]}{Rr['rev']}/{COL[q_]}{Rr['rev']}-1" for p, q_ in [("25", "24"), ("26", "25"), (27, "26"), (28, 27), (29, 28), (30, 29), (31, 30), (32, 31)]}, "0.0%"); Rr["yoy"] = r; r += 1
    # 非 GAAP 營業利益
    oi_r = {}
    for lab, k in [("Domestic", "dom"), ("International", "intl"), ("Aerospace／National Security", "aero"), ("Submarine Systems", "sub"), ("Network Infrastructure", "net"), ("Others", "oth")]:
        oi_r[k] = r; vals = {}
        for p, hc in (("25", "F"), ("26", "G"), ("1H", "I")): vals[p] = f"=Hist!{hc}{HR['op_' + k]}"
        vals["2H"] = f"=G{seg_r[lab]}*Thesis!$F${MR[k]}"; vals[27] = f"=F{r}+G{r}"
        for c in FCOL:
            base = f"Thesis!{c}{TR['S'+k]}*Thesis!$G${MR[k]}"
            if k in ("dom", "intl"): base += f"+Thesis!{c}{E['aiop']}*Thesis!{c}{TR['S'+k]}/Thesis!{c}{TR['pool']}"
            vals[c] = "=" + base
        put(PL, r, pre + "非 GAAP 營業利益：" + lab, "¥B", vals, "#,##0.000", "公司定義的非 GAAP 營業利益（分部利益）；2H27E＝2H 營收 × 2H 利益率路徑；FY2028 起＝AI 前營收 × FY2027E 利益率＋AI 效果" if k == "dom" else None); r += 1
    oi_r["adj"] = r
    put(PL, r, pre + "非 GAAP 營業利益：調整額（公司）", "¥B", {"25": f"=Hist!F{HR['op_adj']}", "26": f"=Hist!G{HR['op_adj']}", "1H": f"=Hist!I{HR['op_adj']}", "2H": "=adj_oi/2", 27: f"=F{r}+G{r}", **{c: "=adj_oi" for c in FCOL}}, "#,##0.000"); r += 1
    Rr["oi_s"] = oi_r
    Rr["ng"] = r; put(PL, r, pre + "非 GAAP 營業利益合計", "¥B", {p: f"=SUM({COL[p]}{oi_r['dom']}:{COL[p]}{oi_r['adj']})" for p in ["25", "26", "1H", "2H", 27] + list(FCOL)}, "#,##0.000", "公司揭露 FY2026 非 GAAP 營業利益見 Hist 頁 ngop（對照，Interested-party）", True); r += 1
    br = {}
    for key, lab, h2, fy in [("ama", "M&A 無形資產攤銷", "=ama_y/2", "=ama_y"), ("mna", "M&A 相關費用", "=mna_2h", "=0"), ("str", "結構改革與減損", "=str_2h", "=0"), ("sbc", "股票薪酬", "=sbc_y/2", "=sbc_y"), ("oth", "其他一次性（土地、事業損益；正值＝費用）", "=oth_2h", "=0")]:
        br[key] = r; i_ = {"ama": 1, "mna": 2, "str": 3, "sbc": 4, "oth": 5}[key]
        put(PL, r, pre + "調節：" + lab, "¥B", {"1H": f"=Hist!I{HR['br_'+str(i_)]}", "2H": h2, 27: f"=F{r}+G{r}", **{c: fy for c in FCOL}}, "#,##0.000", "決算說明資料 p.25；1H 為公司揭露" if key == "ama" else None); r += 1
    br["prev"] = r; put(PL, r, pre + "調節：FY2025A／FY2026A 合計（明細未取得；＝非 GAAP − IFRS，Derived）", "¥B", {"25": f"=D{Rr['ng']}-Hist!F{HR['oi']}", "26": f"=E{Rr['ng']}-Hist!G{HR['oi']}"}, "#,##0.000"); r += 1
    br["rnd"] = r; put(PL, r, pre + "調節四捨五入差（0.1B 精度）", "¥B", {"1H": f"=F{Rr['ng']}-SUM(F{br['ama']}:F{br['oth']})-Hist!I{HR['oi']}", "2H": 0, 27: f"=F{r}+G{r}", **{c: 0 for c in FCOL}}, "#,##0.000", "1H27：公司 0.1B 精度的加總與 IFRS 營業利益之差"); r += 1
    Rr["br"] = br
    Rr["oi"] = r; vals = {"24": f"=Hist!E{HR['oi']}"}
    for p in ["25", "26", "1H", "2H", 27] + list(FCOL): vals[p] = f"={COL[p]}{Rr['ng']}-SUM({COL[p]}{br['ama']}:{COL[p]}{br['rnd']})"
    put(PL, r, pre + "合併營業利益（IFRS）", "¥B", vals, "#,##0.000", bold=True); r += 1
    Rr["chk3"] = r; put(PL, r, f"檢查：分部營業利益合計 − 合併營業利益（情境 {X}；歷史對 Hist 公司值）", "¥B", {"25": f"=D{Rr['oi']}-Hist!F{HR['oi']}", "26": f"=E{Rr['oi']}-Hist!G{HR['oi']}", "1H": f"=F{Rr['oi']}-Hist!I{HR['oi']}"}, "0.000", "分部（非 GAAP）經調節後對公司揭露 IFRS 營業利益；FY2025A、FY2026A 調節為殘差，故為恆等式；1H27 的四捨五入差見調節列"); r += 1
    Rr["opm"] = r; put(PL, r, pre + "營業利益率（IFRS）", "%", {p: f"={COL[p]}{Rr['oi']}/{COL[p]}{Rr['rev']}" for p in YK}, "0.0%"); r += 1
    Rr["ngm"] = r; put(PL, r, pre + "非 GAAP 營業利益率", "%", {p: f"={COL[p]}{Rr['ng']}/{COL[p]}{Rr['rev']}" for p in ["25", "26", "1H", "2H", 27] + list(FCOL)}, "0.0%"); r += 1
    Rr["fin"] = r; put(PL, r, pre + "財務收益淨額（含持分法損益）", "¥B", {"24": f"=Hist!E{HR['pbt']}-Hist!E{HR['oi']}", "25": f"=Hist!F{HR['pbt']}-Hist!F{HR['oi']}", "26": f"=Hist!G{HR['pbt']}-Hist!G{HR['oi']}", "1H": f"=Hist!I{HR['pbt']}-Hist!I{HR['oi']}", "2H": "=fin_net/2", 27: f"=F{r}+G{r}", **{c: "=fin_net" for c in FCOL}}, "#,##0.000"); r += 1
    Rr["pbt"] = r; put(PL, r, pre + "稅前利益", "¥B", {p: f"={COL[p]}{Rr['oi']}+{COL[p]}{Rr['fin']}" for p in YK}, "#,##0.000"); r += 1
    Rr["tax"] = r; put(PL, r, pre + "所得稅", "¥B", {"25": f"=Hist!F{HR['tax']}", "26": f"=Hist!G{HR['tax']}", "1H": f"=F{Rr['pbt']}-Hist!I{HR['ni']}/(1-mi_r)", "2H": f"=tax*G{Rr['pbt']}", 27: f"=F{r}+G{r}", **{c: f"=tax*{c}{Rr['pbt']}" for c in FCOL}}, "#,##0.000", "1H27 稅額：公司半期報告書為 24.538；本列由稅前利益與歸屬母公司淨利以非控制權益比反推（Derived）；FY2024A 所得稅與非控制權益損益未找到，不列"); r += 1
    Rr["pf"] = r; put(PL, r, pre + "當期利益", "¥B", {p: f"={COL[p]}{Rr['pbt']}-{COL[p]}{Rr['tax']}" for p in YK if p != "24"}, "#,##0.000"); r += 1
    Rr["mi"] = r; put(PL, r, pre + "非控制權益損益", "¥B", {"25": f"=D{Rr['pf']}-Hist!F{HR['ni']}", "26": f"=E{Rr['pf']}-Hist!G{HR['ni']}", "1H": f"=F{Rr['pf']}-Hist!I{HR['ni']}", "2H": f"=mi_r*G{Rr['pf']}", 27: f"=F{r}+G{r}", **{c: f"=mi_r*{c}{Rr['pf']}" for c in FCOL}}, "#,##0.000"); r += 1
    Rr["ni"] = r; put(PL, r, pre + "歸屬母公司淨利", "¥B", {"24": f"=Hist!E{HR['ni']}", **{p: f"={COL[p]}{Rr['pf']}-{COL[p]}{Rr['mi']}" for p in YK if p != "24"}}, "#,##0.000", bold=True); r += 1
    Rr["bbt"] = r; put(PL, r, pre + "庫藏股取得", "¥B", {"24": f"=Hist!E{HR['bb']}", "25": f"=Hist!F{HR['bb']}", "26": f"=Hist!G{HR['bb']}", 27: "=bb_27", **{c: "=bb_t" for c in FCOL}}, "#,##0.0"); r += 1
    Rr["she"] = r; put(PL, r, pre + "期末流通股數", "百萬股", {"26": f"=Hist!G{HR['sh_iss']}-Hist!G{HR['sh_tre']}", 27: "=sh_out"}, "#,##0.000")
    for i, c in enumerate(FCOL):
        PL[f"{c}{r}"] = f"={'H' if c=='I' else FCOL[i-1]}{r}-{c}{Rr['bbt']}*1000/(px*(1+bb_pg)^Thesis!{c}{TR['t']})"; PL[f"{c}{r}"].number_format = "#,##0.000"
    r += 1
    Rr["sha"] = r; put(PL, r, pre + "加權平均股數", "百萬股", {"1H": f"=Hist!I{HR['sh_avg']}", "2H": "=sh_out", 27: f"=(F{r}+G{r})/2", **{c: f"=({'H' if c=='I' else FCOL[FCOL.index(c)-1]}{Rr['she']}+{c}{Rr['she']})/2" for c in FCOL}}, "#,##0.000", "歷史 EPS 取公司揭露值"); r += 1
    Rr["eps"] = r; put(PL, r, pre + "EPS（日圓；分割後）", "日圓", {"24": f"=Hist!E{HR['eps']}", "25": f"=Hist!F{HR['eps']}", "26": f"=Hist!G{HR['eps']}", "1H": f"=Hist!I{HR['eps']}", "2H": f"=G{Rr['ni']}*1000/G{Rr['sha']}", 27: f"=H{Rr['ni']}*1000/H{Rr['sha']}", **{c: f"={c}{Rr['ni']}*1000/{c}{Rr['sha']}" for c in FCOL}}, "#,##0.00", bold=True); r += 1
    Rr["dps"] = r; put(PL, r, pre + "每股股利（配息率 × EPS）", "日圓", {"24": f"=Hist!E{HR['dps']}", "25": f"=Hist!F{HR['dps']}", "26": f"=Hist!G{HR['dps']}", 27: f"=payout*H{Rr['eps']}", **{c: f"=payout*{c}{Rr['eps']}" for c in FCOL}}, "#,##0.0"); r += 1
    PR[X] = Rr; r += 1
# 標準損益表（情境 B）
B = PR["B"]; SC_ = {"24": "C", "25": "D", "26": "E", 27: "H", 28: "I", 29: "J", 30: "K", 31: "L", 32: "M"}
IS = {}; ISC = dict(zip(["24", "25", "26", 27, 28, 29, 30, 31, 32], "CDEFGHIJK"))
PL.cell(r, 1, "標準損益表（GAAP；IFRS 口徑；¥B，EPS 日圓）：FY2024A–FY2026A 實績、FY2027E–FY2032E 情境 B（基準）。預測期營業成本、毛利由營業費用率（最近四季持平）推算：營業利益來自分部加總與調節，營業費用＝費用率 × 營收，毛利＝營業利益＋營業費用，營業成本為殘差（Assumed；不改營業利益與淨利）。FY2026A 營業費用含一次性項目（結構改革、減損）。").font = BOLD; IS["note"] = r; r += 1
IS["hdr"] = r; hdr(PL, r, ["項目", "單位", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"]); r += 1
def isr(key, label, unit, f, fmt="#,##0.0"):
    global r
    IS[key] = r; PL.cell(r, 1, label); PL.cell(r, 2, unit)
    for p, c in ISC.items(): x = PL[f"{c}{r}"]; x.value = f(p, c, SC_[p]); x.number_format = fmt
    r += 1
HC = {"24": "E", "25": "F", "26": "G"}
isr("rev", "營收", "¥B", lambda p, c, m: f"={m}{B['rev']}")
isr("yoy", "營收年增率", "%", lambda p, c, m: (f"={c}{IS['rev']}/Hist!D{HR['rev']}-1" if p == "24" else f"={c}{IS['rev']}/{chr(ord(c)-1)}{IS['rev']}-1"), "0.0%")
isr("cogs", "營業成本", "¥B", lambda p, c, m: (f"=Hist!{HC[p]}{HR['cogs']}" if p in HC else f"={c}{IS['rev']}-{c}{IS['rev']+3}"))
isr("gp", "毛利", "¥B", lambda p, c, m: (f"=Hist!{HC[p]}{HR['gp']}" if p in HC else f"={m}{B['oi']}+{c}{IS['rev']+5}"))
isr("gm", "毛利率", "%", lambda p, c, m: f"={c}{IS['gp']}/{c}{IS['rev']}", "0.0%")
isr("opx", "營業費用（販管費與其他損益淨額）", "¥B", lambda p, c, m: (f"={c}{IS['gp']}-{c}{IS['gp']+3}" if p in HC else f"=opx_r*{c}{IS['rev']}"))
isr("oi", "營業利益", "¥B", lambda p, c, m: f"={m}{B['oi']}")
isr("opm", "營業利益率", "%", lambda p, c, m: f"={c}{IS['oi']}/{c}{IS['rev']}", "0.0%")
isr("oth", "其他收入（淨額；財務收益淨額）", "¥B", lambda p, c, m: f"={m}{B['fin']}")
isr("pbt", "稅前利益", "¥B", lambda p, c, m: f"={m}{B['pbt']}")
isr("tax", "所得稅", "¥B", lambda p, c, m: None if p == "24" else f"={m}{B['tax']}")
isr("ni", "稅後淨利（歸屬母公司）", "¥B", lambda p, c, m: f"={m}{B['ni']}")
isr("nm", "淨利率", "%", lambda p, c, m: f"={c}{IS['ni']}/{c}{IS['rev']}", "0.0%")
isr("eps", "EPS（日圓；分割後；PSU／RSU 稀釋影響極小，不另列）", "日圓", lambda p, c, m: f"={m}{B['eps']}", "#,##0.00")
PL.cell(r, 1, "比率區").font = BOLD; IS["ratio"] = r; r += 1
isr("r_yoy", "營收年增率", "%", lambda p, c, m: f"={c}{IS['yoy']}", "0.0%"); isr("r_gm", "毛利率", "%", lambda p, c, m: f"={c}{IS['gm']}", "0.0%"); isr("r_opm", "營業利益率", "%", lambda p, c, m: f"={c}{IS['opm']}", "0.0%")
isr("r_nm", "淨利率", "%", lambda p, c, m: f"={c}{IS['nm']}", "0.0%")
isr("r_niy", "淨利年增率", "%", lambda p, c, m: (f"={c}{IS['ni']}/Hist!D{HR['ni']}-1" if p == "24" else f"={c}{IS['ni']}/{chr(ord(c)-1)}{IS['ni']}-1"), "0.0%")
PL.cell(r + 1, 1, "核對（應為零）").font = BOLD; IS["chk"] = r + 1; r += 2
isr("k1", "營收 − 營業成本 − 毛利", "¥B", lambda p, c, m: f"={c}{IS['rev']}-{c}{IS['cogs']}-{c}{IS['gp']}", "0.000")
isr("k2", "毛利 − 營業費用 − 營業利益", "¥B", lambda p, c, m: f"={c}{IS['gp']}-{c}{IS['opx']}-{c}{IS['oi']}", "0.000")
isr("k3", "稅前 − 所得稅 − 少數股東 − 淨利（FY2024A–FY2026A 對公司揭露）", "¥B", lambda p, c, m: None if p == "24" else f"={c}{IS['pbt']}-{c}{IS['tax']}-{m}{B['mi']}-{c}{IS['ni']}", "0.000")
PR["IS"] = IS
# ===================================== CF
widths(CF)
CF["A1"] = "CF — 現金流與收支關卡（¥B；三情境）。自由現金流＝當期利益＋折舊攤銷（不含使用權資產）− 資本支出（現金）− 營運資金增加；使用權資產折舊視為營業費用（租賃作營業成本，淨債務不含租賃負債，G2-5）。不含併購現金流（CSG 收購 413.4 十億日圓已於 2026-09-30 資產負債表反映；公司 FY2027 FCF 指引 −90.0 含此項，口徑不同）。"
r = 4; CR = {}
for X in "ABC":
    head(CF, r, f"情境 {X}" + ("（基準）" if X == "B" else "")); r += 1; Rr = {}; p_ = PR[X]
    cols = ["H"] + list(FCOL)
    def cr(k, label, f, fmt="#,##0.0", note=None, bold=False):
        global r
        Rr[k] = r; put(CF, r, label, "¥B", {c: f(c) for c in cols}, fmt, note, bold); r += 1
    prv = lambda c: ("H" if c == "I" else chr(ord(c) - 1))
    cr("ni", "當期利益", lambda c: f"=PL!{COL[c]}{p_['pf']}")
    cr("da", "折舊攤銷（不含使用權資產）", lambda c: f"=da_r*PL!{COL[c]}{p_['rev']}")
    cr("cx", "資本支出（現金，有形＋無形）", lambda c: f"=capex_r*PL!{COL[c]}{p_['rev']}")
    cr("wc", "營運資金增加", lambda c: f"=wc_k*(PL!{COL[c]}{p_['rev']}-" + (f"{H_('rev','G')})" if c == "H" else f"PL!{prv(c)}{p_['rev']})"))
    cr("fcf", "自由現金流（租賃作營業成本口徑）", lambda c: f"={c}{Rr['ni']}+{c}{Rr['da']}-{c}{Rr['cx']}-{c}{Rr['wc']}", bold=True)
    cr("div", "股利", lambda c: f"=payout*PL!{COL[c]}{p_['ni']}")
    cr("fcfd", "自由現金流扣股利", lambda c: f"={c}{Rr['fcf']}-{c}{Rr['div']}", bold=True)
    cr("bb", "庫藏股", lambda c: f"=PL!{COL[c]}{p_['bbt']}")
    cr("cend", "期末現金（FY2027E 自 2026-09-30 實績起算下半年；之後滾動；債務持平）", lambda c: (f"=cash_0+H{Rr['fcfd']}*PL!G{p_['rev']}/PL!H{p_['rev']}" if c == "H" else f"={prv(c)}{r}+{c}{Rr['fcfd']}") + f"-{c}{Rr['bb']}", note="FY2027E 下半年自由現金流以營收比例分攤全年（上半年已含在 2026-09-30 現金內）")
    cr("nc", "淨現金（現金 − 有利子負債，不含租賃負債）", lambda c: f"={c}{Rr['cend']}-(debt_0-lease_x)")
    CR[X] = Rr; r += 1
GATE = r
CF.cell(r, 1, "收支關卡：FY2027E–FY2031E 自由現金流扣股利合計（A／B／C，¥B）").font = BOLD
for j, X in enumerate("ABC"): c = CF.cell(r, 2 + j, f"=SUM(H{CR[X]['fcfd']}:L{CR[X]['fcfd']})"); c.number_format = "#,##0.0"
r += 1
CF.cell(r, 1, "最低年末現金（FY2027E–FY2031E，A／B／C）")
for j, X in enumerate("ABC"): CF.cell(r, 2 + j, f"=MIN(H{CR[X]['cend']}:L{CR[X]['cend']})").number_format = "#,##0.0"
GATE_MIN = r; r += 1
CF.cell(r, 1, "檢查：資本支出 ≥ 折舊 ×(1＋g)（稅後永續年）"); CF.cell(r, 2, '=IF(capex_r>=da_r*(1+MIN(g_tv,rf)),"通過","不通過")'); CHK_CX = r
# ===================================== Val
V["A1"] = "Val — 估值：DCF（FCFF，明確期到 FY2032，各年期中折現、永續價值折現到 FY2032 年底，評價日 2026-09-30）與 Comparable（同業中位 P/S × 相對倍數 × 目標時點 TTM 營收）各半；情境權重 25／50／25（In 頁）。目標價為股價基準日起 12 個月。"
V["A2"] = "Comparable 不做分部加總：NEC 的分部只揭露非 GAAP 營業利益，無分部 EBITDA 或可比的分部倍數（原則第 4 節，README 寫明）；以整家公司 P/S 為主腿，市值口徑（不加淨現金、不扣淨債務與非控制權益），每股除以基本流通股數。"
VR = {}; r = 4
def vrow(k, label, b=None, c=None, d=None, fmt="#,##0.00", note=None, bold=False):
    global r
    VR[k] = r; V.cell(r, 1, label)
    if bold: V.cell(r, 1).font = BOLD
    for col, v in (("B", b), ("C", c), ("D", d)):
        if v is not None: V[f"{col}{r}"] = v; V[f"{col}{r}"].number_format = fmt
    if note: V.cell(r, 5, note)
    r += 1
hdr(V, r, ["折現率與資本結構", "數值", "", "", "說明"]); r += 1
vrow("emkt", "股權市值（現價 × 流通股數，¥B）", "=px*sh_out/1000", fmt="#,##0.0")
vrow("dmkt", "債務（有利子負債 − 租賃負債；租賃作營業成本口徑，¥B）", "=debt_0-lease_x", fmt="#,##0.0")
vrow("ke", "股權成本 ke＝rf＋β×ERP", "=rf+beta*erp", fmt="0.00%")
vrow("kdat", "稅後負債成本", "=kd*(1-tax)", fmt="0.00%")
vrow("g", "永續成長率 g＝MIN(g 上限, rf)", "=MIN(g_tv,rf)", fmt="0.00%")
vrow("wacc", "WACC", f"=(B{VR['emkt']}*B{VR['ke']}+B{VR['dmkt']}*B{VR['kdat']})/(B{VR['emkt']}+B{VR['dmkt']})+wacc_adj", fmt="0.00%")
vrow("ronic", "RONIC", f"=B{VR['wacc']}+ronic_sp", fmt="0.00%")
vrow("stub", "2H27E 期間（年）＝2027-03-31 − 評價日", "=(DATE(2027,3,31)-val_date)/365", fmt="0.000")
vrow("tau", "評價日至目標時點（年）", "=(tp_date-val_date)/365", fmt="0.000")
vrow("dps_t", "持有期間每股股利（FY2027 期末＋FY2028 中間，日圓；FY2027 指引 DPS 40 − 已除權中間股利 20＋½ FY2028 模型 DPS）", f"=dps_27g-dps_int+0.5*PL!I{PR['B']['dps']}", fmt="#,##0.0", note="FY2027 取公司指引 40（Interested-party；中間 20 已除權，故只剩期末 20）；FY2028 中間取情境 B 模型 DPS 的一半")
vrow("sh_t", "評價日稀釋股數（百萬股；流通股數＋RSU；PSU 只在 Sens）", "=sh_out+dil_sh", fmt="#,##0.000", note="2026-09-30 流通股數減公開收購買回；RSU 已含在信託持股")
r += 1
FC_ = {}
for X in "ABC":
    hdr(V, r, [f"DCF 情境 {X}（¥B）", "", "", "", "", "2H27E", "", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E", "終值"]); r += 1; p_ = PR[X]; Rr = {}
    cols = ["G", "I", "J", "K", "L", "M"]
    def fr(k, label, f, fmt="#,##0.0", tv=None):
        global r
        Rr[k] = r; V.cell(r, 1, label)
        for c in cols: V[f"{c}{r}"] = f(c); V[f"{c}{r}"].number_format = fmt
        if tv: V[f"N{r}"] = tv; V[f"N{r}"].number_format = fmt
        r += 1
    prv = lambda c: ("H" if c == "I" else chr(ord(c) - 1))
    fr("rev", "營收", lambda c: f"=PL!{c}{p_['rev']}")
    fr("ebit", "營業利益（EBIT；IFRS）", lambda c: f"=PL!{c}{p_['oi']}")
    fr("nopat", "NOPAT＝EBIT×(1−稅率)", lambda c: f"={c}{Rr['ebit']}*(1-tax)", tv=f"=M{r}*(1+$B${VR['g']})")
    fr("da", "＋折舊攤銷（不含使用權資產）", lambda c: f"=da_r*{c}{Rr['rev']}")
    fr("cx", "−資本支出", lambda c: f"=capex_r*{c}{Rr['rev']}")
    # v0.3：租賃作營業成本（不列債務）→ 租賃利息也要扣；利息隨營收放大，2H27 計半年；終值扣永續成長的利息
    fr("li", "−租賃利息（稅後；租賃負債 × 利率，隨營收放大）", lambda c: ("=lease_x*lease_ir*(1-tax)/2" if c == "G" else f"=lease_x*lease_ir*(1-tax)*{c}{Rr['rev']}/PL!H{p_['rev']}"), tv=f"=M{r}*(1+$B${VR['g']})")
    fr("wc", "−營運資金增加", lambda c: f"=wc_k*({c}{Rr['rev']}-" + (f"({H_('rev','G')}-{H_('rev','H')}))" if c == "G" else f"{'PL!H'+str(p_['rev']) if c=='I' else prv(c)+str(Rr['rev'])})"))
    fr("fcff", "FCFF", lambda c: f"={c}{Rr['nopat']}+{c}{Rr['da']}-{c}{Rr['cx']}-{c}{Rr['li']}-{c}{Rr['wc']}", tv=f"=(N{Rr['nopat']}*(1-$B${VR['g']}/$B${VR['ronic']})-N{Rr['li']})/($B${VR['wacc']}-$B${VR['g']})")
    fr("t", "折現年數（期中）", lambda c: {"G": f"=$B${VR['stub']}/2", "I": f"=$B${VR['stub']}+0.5", "J": f"=$B${VR['stub']}+1.5", "K": f"=$B${VR['stub']}+2.5", "L": f"=$B${VR['stub']}+3.5", "M": f"=$B${VR['stub']}+4.5"}[c], "0.000", tv=f"=$B${VR['stub']}+5")
    fr("pv", "現值", lambda c: f"={c}{Rr['fcff']}/(1+$B${VR['wacc']})^{c}{Rr['t']}", tv=f"=N{Rr['fcff']}/(1+$B${VR['wacc']})^N{Rr['t']}")
    fr("pvn", "其中 NOPAT 部分現值（反向 DCF 用）", lambda c: f"={c}{Rr['nopat']}/(1+$B${VR['wacc']})^{c}{Rr['t']}", tv=f"=N{Rr['nopat']}*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^N{Rr['t']}")
    Rr["ev"] = r; V.cell(r, 1, f"企業價值 EV（情境 {X}）"); V[f"B{r}"] = f"=SUM(G{Rr['pv']}:N{Rr['pv']})"; V[f"B{r}"].number_format = "#,##0.0"; r += 1
    Rr["tvs"] = r; V.cell(r, 1, "終值占 EV"); V[f"B{r}"] = f"=N{Rr['pv']}/B{Rr['ev']}"; V[f"B{r}"].number_format = "0.0%"; r += 1
    Rr["eq"] = r; V.cell(r, 1, "股權價值＝EV＋現金＋非營業權益投資−（有利子負債−租賃負債）−已除權未付股利−非控制權益"); V[f"B{r}"] = f"=B{Rr['ev']}+cash_0+eq_inv-(debt_0-lease_x)-div_acc-mi_0"; V[f"B{r}"].number_format = "#,##0.0"; r += 1
    Rr["v0"] = r; V.cell(r, 1, "每股價值（評價日，日圓；稀釋股數）"); V[f"B{r}"] = f"=B{Rr['eq']}*1000/B{VR['sh_t']}"; V[f"B{r}"].number_format = "#,##0"; r += 1
    Rr["vt"] = r; V.cell(r, 1, f"DCF 情境 {X} 每股價值推到目標時點（×(1+ke)^期間 − 股利；0 為下限）"); V[f"B{r}"] = f"=MAX(0,B{Rr['v0']}*(1+$B${VR['ke']})^$B${VR['tau']}-$B${VR['dps_t']})"; V[f"B{r}"].number_format = "#,##0"; r += 1
    FC_[X] = Rr; r += 1
hdr(V, r, ["結論", "數值", "情境 A", "情境 B", "說明"]); r += 1
vrow("px", "現價（日圓）", "=px", fmt="#,##0", note=None)
V.cell(VR["px"], 5, '="現價日 "&TEXT(px_date,"yyyy-mm-dd")&"（逾期標示見 README 市場資料日期）"')
vrow("tpdcf", "DCF 目標價（情境加權）", f"=tp_wA*B{FC_['A']['vt']}+tp_wB*B{FC_['B']['vt']}+tp_wC*B{FC_['C']['vt']}", f"=B{FC_['A']['vt']}", f"=B{FC_['C']['vt']}", fmt="#,##0", note="情境 A（C 欄）、情境 C（D 欄）；情境 B 見上方")
vrow("f_ttm", "TTM 營收權重 f（目標時點 TTM 中 FY2028 的占比：目標時點 − 2027-03-31）", "=(tp_date-DATE(2027,3,31))/365", fmt="0.000")
for X in "ABC": vrow("ttm" + X, f"目標時點 TTM 營收（十億日圓；情境 {X}）", f"=(1-$B${VR['f_ttm']})*PL!H{PR[X]['rev']}+$B${VR['f_ttm']}*PL!I{PR[X]['rev']}", fmt="#,##0.0", note="FY2027E 與 FY2028E 依月數加權")
vrow("comp_raw", "Comparable 目標價（主腿：同業中位 P/S × 本公司目標時點 TTM 營收 ÷ 基本流通股數，rel_mult＝1.00 未調整，情境加權）", f"=(ps_med*(tp_wA*B{VR['ttmA']}+tp_wB*B{VR['ttmB']}+tp_wC*B{VR['ttmC']})-nci_cmp*mi_0)*1000/sh_out", fmt="#,##0", note="P/S 口徑與 PS／PSG 相對值同口徑（G6）；同業 P/S 取 " + PPF + "（價格日見 In 頁 ps_q）；市值口徑：不加淨現金、不扣淨債務與非控制權益；每股除以基本流通股數（與同業 P/S 的市值口徑一致）")
vrow("tpcomp", "Comparable 目標價（相對倍數調整後）", f"=(ps_med*rm_adj*(tp_wA*B{VR['ttmA']}+tp_wB*B{VR['ttmB']}+tp_wC*B{VR['ttmC']})-nci_cmp*mi_0)*1000/sh_out", fmt="#,##0", note="係數取歷史相對倍數 geo_base（In 頁 rm_adj，Derived；PS 與 PSG 兩讀數幾何平均）；不再扣非控制權益（v0.3；nci_cmp＝1 為舊法）")
vrow("tp", "目標價（DCF 與 Comparable 加權）", f"=w_dcf*B{VR['tpdcf']}+(1-w_dcf)*B{VR['tpcomp']}", fmt="#,##0", bold=True)
vrow("up", "上檔空間：加權目標價", f"=B{VR['tp']}/px-1", fmt="+0.0%;-0.0%", note="目標價為股價基準日起 12 個月；折現期間自評價日起（見上方），上檔空間不是年化報酬")
vrow("upd", "上檔空間：DCF", f"=B{VR['tpdcf']}/px-1", fmt="+0.0%;-0.0%")
vrow("upc", "上檔空間：Comparable", f"=B{VR['tpcomp']}/px-1", fmt="+0.0%;-0.0%")
vrow("tier", "估值評等（只看上檔空間）", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))', fmt="@", note="級距：> +50%、> +25%、≥ −25%、≥ −50%（原則第 10 節第 24 條）")
vrow("gate", "入不敷出判定用：收支關卡合計（情境 B，¥B）", f"=CF!C{GATE}", fmt="#,##0.0")
vrow("gate_t", "入不敷出判定", f'=IF(B{VR["gate"]}<0,"不通過","通過")', fmt="@")
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate"]}<0,OR(B{VR["tier"]}="買進",B{VR["tier"]}="強力買進")),"收支不足",B{VR["tier"]})', fmt="@", bold=True)
vrow("cons", "市場共識目標價（13 家平均，StockAnalysis 頁面日 2026-11-15；Interested-party：賣方）", P["tp_cons_avg"], fmt="#,##0")
V.cell(VR["cons"], 3, "家數"); V.cell(VR["cons"], 4, P["tp_cons_n"])
vrow("scen_up", "情境目標價 A／B／C（加權＝w×DCF＋(1−w)×Comparable）", None)
for j, X in enumerate("ABC"): V.cell(VR["scen_up"], 2 + j, f"=w_dcf*B{FC_[X]['vt']}+(1-w_dcf)*(ps_med*rm_adj*B{VR['ttm'+X]}-nci_cmp*mi_0)*1000/sh_out").number_format = "#,##0"
vrow("ps_now", "本公司現行 P/S ÷ 同業中位 P/S（現行相對值；G2-6、第 47 條）", "=ps_own/ps_med", fmt="0.00", note="現行相對值＝NEC 現行 P/S ÷ 同業中位 P/S；歷史相對倍數基準 rm_adj 見 In 頁；兩者之差即 Comparable 低於現價的主因（README 合理性關卡診斷）")
vrow("ref1", "對照列（不進加權）：Comparable，rel_mult＝1.00（同業中位 P/S × 情境加權 TTM 營收）", f"=B{VR['comp_raw']}", fmt="#,##0", note="讀數 1：不調整相對倍數")
vrow("ref2", "對照列（不進加權）：Comparable，rel_mult＝本公司現行相對值（現行 P/S ÷ 同業中位）", f"=(ps_med*B{VR['ps_now']}*(tp_wA*B{VR['ttmA']}+tp_wB*B{VR['ttmB']}+tp_wC*B{VR['ttmC']})-nci_cmp*mi_0)*1000/sh_out", fmt="#,##0", note="讀數 2：假設相對倍數維持現行水準（5 年相對倍數由低點上升後，歷史中位低於現行）")
vrow("ref3", "對照列（不進加權）：Comparable，rel_mult＝最近 8 季中位（In 頁，最近 8 季中位）", f"=(ps_med*rm_8q*(tp_wA*B{VR['ttmA']}+tp_wB*B{VR['ttmB']}+tp_wC*B{VR['ttmC']})-nci_cmp*mi_0)*1000/sh_out", fmt="#,##0", note="讀數 3：歷史相對倍數取最近 8 季中位（不進基準）")
vrow("gap_dcf_cmp", "DCF 與 Comparable 落差（日圓）＝DCF − Comparable", f"=B{VR['tpdcf']}-B{VR['tpcomp']}", fmt="#,##0")
vrow("ps_eff", "主腿有效 P/S（同業中位 P/S × rel_mult）", "=ps_med*rm_adj", fmt="0.00")
vrow("impl_ps", "DCF 隱含 P/S（DCF 目標價 × 評價日稀釋股數 ÷ 情境 B 目標時點 TTM 營收）", f"=B{VR['tpdcf']}*B{VR['sh_t']}/1000/B{VR['ttmB']}", fmt="0.00")
vrow("gap_ps", "  其中：倍數差（DCF 隱含 P/S − 主腿有效 P/S）× 情境 B 目標時點 TTM 營收 ÷ 股數", f"=(B{VR['impl_ps']}-B{VR['ps_eff']})*B{VR['ttmB']}*1000/B{VR['sh_t']}", fmt="#,##0", note="落差來源：折現率（β 偏低）、終值、倍數口徑；股票薪酬（EBIT 已扣，見 Recon 加回對照）；槓桿（淨債務；Comparable 主腿為股權口徑不調整）；時點（DCF 自評價日、Comparable 為目標時點）")
vrow("wdcf_sh", "加權目標價中 DCF 貢獻／Comparable 貢獻（¥/股）", f"=w_dcf*B{VR['tpdcf']}", f"=(1-w_dcf)*B{VR['tpcomp']}", fmt="#,##0")
# v0.3：評等對照（活公式；不進加權目標價）：B＝目標價、C＝上檔空間、D＝評等、E＝相對倍數
V.cell(r, 1, "評等對照（B＝目標價；C＝上檔空間；D＝評等；E＝相對倍數；不進加權目標價）").font = BOLD; r += 1
def altrow(k, label, f, e=None):
    vrow(k, label, f, fmt="#,##0"); rr = VR[k]
    V[f"C{rr}"] = f"=B{rr}/px-1"; V[f"C{rr}"].number_format = "+0.0%;-0.0%"
    V[f"D{rr}"] = f'=IF(C{rr}>0.5,"強力買進",IF(C{rr}>0.25,"買進",IF(C{rr}>=-0.25,"中立",IF(C{rr}>=-0.5,"放空","強力放空"))))'
    if e is not None: V[f"E{rr}"] = e; V[f"E{rr}"].number_format = "0.000"
for k_, lab_, e_ in (("alt_ps", "加權，相對倍數只用 PS 讀數（20 季中位）", "=rm_ps"), ("alt_8q", "加權，相對倍數＝最近 8 季中位", "=rm_8q"), ("alt_now", "加權，相對倍數＝本公司現行相對值", f"=B{VR['ps_now']}"), ("alt_one", "加權，相對倍數＝1", "=1")):
    altrow(k_, lab_, f"=w_dcf*B{VR['tpdcf']}+(1-w_dcf)*B{VR['comp_raw']}*E{r}", e_)
altrow("alt_dcf", "只看 DCF", f"=B{VR['tpdcf']}"); altrow("alt_comp", "只看同業比較", f"=B{VR['tpcomp']}")
vrow("rm_flip", "評等分界的相對倍數（高於此值為中立，低於為放空；其他輸入不變）", f"=((0.75*px-w_dcf*B{VR['tpdcf']})/(1-w_dcf)*sh_out/1000+nci_cmp*mi_0)/(ps_med*(tp_wA*B{VR['ttmA']}+tp_wB*B{VR['ttmB']}+tp_wC*B{VR['ttmC']}))", fmt="0.000")
V.column_dimensions["A"].width = 70; V.column_dimensions["E"].width = 60
VAL_END = r
# ===================================== RevDCF
RV["A1"] = "RevDCF — 反向 DCF：現價隱含什麼（情境 B；封閉解：FCFF 對營業利益線性，解營業利益縮放倍數使目標價＝現價）"
RV["A2"] = "解法：每股目標價＝MAX(0, [(λ×NOPAT 現值＋其餘現值＋淨現金)×1000÷股數]×(1+ke)^τ − 股利)；令其＝現價，λ 為所有預測年營業利益的共同縮放倍數（含終值）。"
RVR = {}; Bf = FC_["B"]; r = 4
def rv(k, label, f, fmt="#,##0.00"):
    global r
    RVR[k] = r; RV.cell(r, 1, label); RV[f"B{r}"] = f; RV[f"B{r}"].number_format = fmt; r += 1
rv("pn", "NOPAT 部分現值（含終值，¥B）", f"=SUM(Val!G{Bf['pvn']}:N{Bf['pvn']})", "#,##0.0")
rv("po", "其餘現值（折舊 − 資本支出 − 租賃利息 − 營運資金，¥B）", f"=SUM(Val!G{Bf['pv']}:N{Bf['pv']})-SUM(Val!G{Bf['pvn']}:N{Bf['pvn']})", "#,##0.0")
rv("nc", "淨現金與非營業項目（現金 ＋ 權益投資 −（有利子負債 − 租賃負債）− 未付股利 − 非控制權益，¥B）", "=cash_0+eq_inv-(debt_0-lease_x)-div_acc-mi_0", "#,##0.0")
rv("v0", "現價隱含的評價日每股價值（日圓）＝(現價＋股利)÷(1+ke)^τ", f"=(px+Val!B{VR['dps_t']})/(1+Val!B{VR['ke']})^Val!B{VR['tau']}", "#,##0")
rv("lam", "隱含營業利益縮放倍數 λ", f"=(B{RVR['v0']}*Val!B{VR['sh_t']}/1000-B{RVR['nc']}-B{RVR['po']})/B{RVR['pn']}", "0.000")
rv("m0", "模型 FY2032E 營業利益率（IFRS，情境 B）", f"=PL!M{PR['B']['opm']}", "0.0%")
rv("m1", "現價隱含 FY2032E 營業利益率（＝模型 × λ）", f"=B{RVR['m0']}*B{RVR['lam']}", "0.0%")
rv("oi0", "模型 FY2032E 營業利益（¥B）", f"=PL!M{PR['B']['oi']}", "#,##0.0")
rv("oi1", "現價隱含 FY2032E 營業利益（¥B）", f"=B{RVR['oi0']}*B{RVR['lam']}", "#,##0.0")
rv("ps1", "現行 P/S（現價 ÷ 情境 B 目標時點 TTM 營收 × 股數；模型口徑）", f"=px*Val!B{VR['sh_t']}/1000/Val!B{VR['ttmB']}", "0.00")
rv("ps2", "同業中位 P/S（對照列）", "=ps_med", "0.00")
rv("ps3", "Comparable 目標價 ÷ 現價（Comparable 單法）", f"=Val!B{VR['tpcomp']}/px", "0.00")
RV["A20"] = f'="現價隱含 FY2032E 營業利益率 "&TEXT(B{RVR["m1"]},"0.0%")&"，模型 "&TEXT(B{RVR["m0"]},"0.0%")&"；現價"&IF(B{RVR["lam"]}>1,"高於","低於")&"模型 DCF 所需的利潤（λ＝"&TEXT(B{RVR["lam"]},"0.00")&"）。"'
RV["A21"] = f'="現金流折現法：支持現價需要 FY2032E 營業利益 ¥"&TEXT(B{RVR["oi1"]},"#,##0")&"B（模型 ¥"&TEXT(B{RVR["oi0"]},"#,##0")&"B）；對照：同業中位 P/S "&TEXT(B{RVR["ps2"]},"0.00")&" 倍，現行 P/S（目標時點營收）"&TEXT(B{RVR["ps1"]},"0.00")&" 倍。"'
RV.column_dimensions["A"].width = 80
# ===================================== Val：同業（P/S；G2-6）
r = VAL_END + 1
V.cell(r, 1, "同業 P/S（Comparable 主腿；" + PPF + "，市值÷最新 TTM 營收；價格日 " + _PSQ + "，非此日者標逾期；同業 6 家，不做迴歸）").font = BOLD; r += 1
hdr(V, r, ["同業", "價格日", "P/S", "來源", "價格日（日期）", "逾期"]); r += 1
PS_A = r
for nm_, fq_, ps_, src_ in PSPEERS:
    V.cell(r, 1, nm_); V.cell(r, 2, fq_); V.cell(r, 3, ps_).number_format = "0.00"; V.cell(r, 4, src_); V.cell(r, 5, datetime.date.fromisoformat(fq_)).number_format = "yyyy-mm-dd"
    V.cell(r, 6, f'=IF(ABS(NETWORKDAYS(E{r},px_date))-1>2,"逾期","")'); r += 1
PS_B = r - 1; VR["ps_a"], VR["ps_b"] = PS_A, PS_B
IN[f"E{IN_ROW['ps_med']}"] = OVR["ps_med"] if "ps_med" in OVR else f"=MEDIAN(Val!C{PS_A}:C{PS_B})"
V.cell(r, 1, "同業 P/S 中位數"); V.cell(r, 3, f"=MEDIAN(C{PS_A}:C{PS_B})").number_format = "0.00"; VR["ps_medrow"] = r; r += 1
V.cell(r, 1, "同業 P/S 資料庫最近一季中位數（2026-06-30；對照）"); V.cell(r, 3, "=ps_db").number_format = "0.00"; VR["ps_dbrow"] = r; r += 1
V.cell(r, 1, "NEC 現行 P/S（" + PXS + " 市值 ÷ TTM 營收）"); V.cell(r, 3, "=ps_own").number_format = "0.00"; VR["ps_ownrow"] = r; r += 1
V.cell(r, 1, "同業會計準則：Fujitsu、Hitachi、NRI、BIPROGY、TIS 為 IFRS；NS Solutions 為 J-GAAP；P/S 對租賃處理不敏感（營收不受租賃資本化影響）"); r += 1
# ===================================== Recon
RC["A1"] = "Recon — 對帳：本模型 vs 公司指引與市場共識（指引與共識為 Interested-party；找不到者寫「未找到」；口徑不同者不判定差異；¥B）。"
RCR = {}; r = 3
def rcrow(k, lab, vals):
    global r
    RCR[k] = r; RC.cell(r, 1, lab)
    for j, v in enumerate(vals, 2):
        if v is not None: RC.cell(r, j, v)
    r += 1
def rch(k, lab):
    global r
    RCR[k] = r; RC.cell(r, 1, lab).font = BOLD
    for j, h in enumerate(["本模型", "指引", "共識", "共識口徑", "說明"], 2): RC.cell(r, j, h).font = BOLD
    r += 1
Bm = PR["B"]
DIFF = lambda rr, ex="": f'="差 "&TEXT(B{rr}/C{rr}-1,"+0.0%;-0.0%")&"（本模型 ÷ 指引 − 1）{ex}"'
rch("h1", "1. 合併層：FY2027E（情境 B；3 月期；公司指引為 2026-10-28）")
rr_ = r; rcrow("rev27", "營收", [f"=PL!H{Bm['rev']}", G(P["guid_rev27"]), "未找到", "—", None])
RC.cell(rr_, 6, DIFF(rr_, "。共識：財報後未找到；模型 2H27E 以 1H27 年增 × 延續比例推，不以指引反推。"))
rr_ = r; rcrow("ng27", "非 GAAP 營業利益（公司定義）", [f"=PL!H{Bm['ng']}", G(P["guid_ngop27"]), "未找到", "—", None])
RC.cell(rr_, 6, DIFF(rr_, "。指引為公司定義口徑（Interested-party）；差距主要來自 Domestic 營收基準（見下列分部）。"))
rcrow("oi27", "營業利益（IFRS）", [f"=PL!H{Bm['oi']}", "未找到", "未找到", "—", "公司未揭露 IFRS 營業利益指引（只揭露非 GAAP）；本模型值＝非 GAAP 合計 − 調節項"])
rcrow("ni27", "歸屬母公司淨利（IFRS）", [f"=PL!H{Bm['ni']}", "未找到", "未找到", "—", "公司指引為非 GAAP 純利 310.0（口徑不同，不判定差異；調節項含 M&A 攤銷與一次性損益）"])
rcrow("eps27", "EPS（日圓）", [f"=PL!H{Bm['eps']}", "未找到", "未找到", "—", "EPS 指引未找到；本模型股數由庫藏股假設決定"])
rr_ = r; rcrow("dps27", "每股股利（日圓）", [f"=PL!H{Bm['dps']}", P["guid_dps27"], "未找到", "—", "指引 40（中間 20 已宣告）；本模型＝配息率 × EPS（供收支關卡）；Val 持有期間股利改取指引 40（Interested-party），不用本模型值"])
rcrow("fcf27", "自由現金流（十億日圓）", [f"=CF!H{CR['B']['fcf']}", G(P["guid_fcf27"]), "未找到", "—", "口徑不同：公司指引 −90.0 含 CSG 收購現金流出（413.4）；本模型不含併購，故不判定差異"])
rcrow("mt31", "FY2031E 非 GAAP 營業利益率（比率）對公司中期目標 ≥ 15%", [f"=PL!L{Bm['ngm']}", 0.15, "未找到", "—", "公司中期目標（FY2031，Interested-party）；本版基準持平於 FY2027E 利益率，不取用目標"])
rcrow("gap", "非 GAAP 營業利益：本模型 − 指引（¥B）", [f"=B{RCR['ng27']}-C{RCR['ng27']}", None, None, None, "差距來源見分部層"])
rch("h1b", "1b. 分部層：FY2027E（情境 B）對公司分部指引（營收與非 GAAP 營業利益）")
GS = P["guid_sub27"]; LB = {"dom": "Domestic", "intl": "International", "aero": "Aerospace／National Security", "sub": "Submarine Systems", "net": "Network Infrastructure", "oth": "Others"}
for k, lab in LB.items():
    rr_ = r; g_rev, g_op = (GS[lab] if lab in GS else P["guid_oth27"])
    rcrow("sg_r_" + k, f"{lab}：營收", [f"=PL!H{Bm['seg'][lab]}", g_rev, "未找到", "—", None])
    RC.cell(rr_, 6, DIFF(rr_))
    rr_ = r
    rcrow("sg_o_" + k, f"{lab}：非 GAAP 營業利益", [f"=PL!H{Bm['oi_s'][k]}", g_op, "未找到", "—", None])
    RC.cell(rr_, 6, '="差 "&TEXT(B%d-C%d,"+0.0;-0.0")&" 十億日圓"' % (rr_, rr_))
rr_ = r; rcrow("sg_adj", "調整額（公司）", [f"=PL!H{Bm['oi_s']['adj']}", P["guid_adj27"], "未找到", "—", "指引 −54.0 含約 30 十億日圓備抵（Interested-party）；本模型取 1H27 年化，低端為指引"])
rch("h2", "2. 共識與目標價")
rcrow("c1", "賣方平均目標價與家數（日圓）", [f"=Val!B{VR['tp']}", None, P["tp_cons_avg"], "13 家平均（StockAnalysis，頁面日 2026-11-15；Interested-party：賣方）", "只作對照，不作為模型輸入；財報後共識的 EPS 與營收未找到"])
rcrow("c2", "FY2028 營收與利潤共識", [f"=PL!I{Bm['rev']}", None, "未找到", "—", "FY2028 共識未找到（StockAnalysis 預測頁未能取得）"])
rch("h3", "3. 同業與日期（G2-6、G2-10）")
rcrow("p1", "（對照列）同業中位 P/S／現行 NEC ÷ 中位", [f"=Val!C{VR['ps_medrow']}", None, f"=Val!B{VR['ps_now']}", "P/S（市值 ÷ TTM 營收）", "同業 6 家（資料庫最近一季中位 %.2f）；" % PS_DB + "價格日與股價基準日不一致者標逾期（Val 頁）；不做迴歸；以歷史相對倍數 rm_adj（Derived）調整"])
RC.cell(r + 1, 1, '="同業逾期 "&COUNTIF(Val!F%d:F%d,"逾期")&" 家（日期相差超過 2 個交易日）；10 年期公債殖利率資料日 "&TEXT(rf_date,"yyyy-mm-dd")&"；現價日 "&TEXT(px_date,"yyyy-mm-dd")&"。"' % (PS_A, PS_B))
RC.cell(r + 2, 1, "4. 口徑（G6）：Comparable 主腿為 P/S＝同業中位 P/S（relmult_hist，市值÷TTM 營收）× rel_mult × 本公司目標時點 TTM 營收，扣非控制權益後 ÷ 評價日稀釋股數，與 PS／PSG 相對值同口徑。補 2026-09-30 一季後 PSG 有效點 12，剛好達門檻，PSG 讀數與 PS 讀數幾何平均作基準；PSG 各季相對值由 0.18 到 3.16，雜訊大，只用 PS 讀數的結果並列在 Val 評等對照。")
RC.cell(r + 3, 1, "5. 會計準則：NEC 為 IFRS；同業 6 家含 IFRS 5 家、J-GAAP 1 家（NS Solutions）；P/S 對租賃處理不敏感，本模型未用 EV／EBITDA 與 P/E（前瞻 EPS 共識未取得）。")
RC.cell(r + 4, 1, "6. 股數：流通股數＝發行 1,364.249315M − 庫藏 37.905298M（2026-03-31 決算短信封面；2026-09-30 封面值未找到）；1H27 現金流無庫藏股取得，視為持平。稀釋＝只計 RSU 0.413129M；PSU 2.214215M 為績效型（現金與股票混合給付，無達標機率證據）不進基準，只在 Sens 高案全額計入（G12-1）；無選擇權、無可轉債（附註未見）。2025-04-01 一分五股拆股，全數每股數字為分割後口徑。")
RC.cell(r + 5, 1, "7. 淨債務口徑：有利子負債（公司口徑，含 IFRS 16 租賃負債）扣租賃負債 177.656（2026-09-30）＝ 597.1；v0.4 起另加非營業權益投資 197.5、扣已除權未付股利 26.6；使用權資產折舊視為營業費用，不加回；Sens 另列租賃全數計入債務的低端案。")
RC.cell(r + 6, 1, "8. 未找到：見 data/research_nec.md 第 9 節（FY2022–FY2024 新口徑分部、財報後共識與 FY2028 共識、第二來源 β、BluStellar 與 AI 的 token 或代理任務量、數值利用率與工時與單價、員工數原始來源）。")
RCR["emp_row"] = r + 7
RC.cell(r + 7, 1, '="9. 隱含交付人員（AI 前，FY2027E，情境基準 rate0）約 "&TEXT(Thesis!H%d,"#,##0")&" 人，對連結員工數 "&TEXT(%s,"#,##0")&" 人（Interested-party，彙整頁日期未標，含非 IT 員工）；兩者口徑不同（International 含 CSG 軟體營收、單價 Analogy），只作量級檢查，不判定。"' % (TR["Np"], H_("o_emp", "I")))
RCR["sbc_h"] = r + 9
RC.cell(r + 9, 1, "10. DCF（股票薪酬加回）對照：只作對照，不進加權目標價；EBIT（IFRS）已扣股票薪酬（1H27 調節表 2.2），加回為對照讀數").font = BOLD
for j, h in enumerate(["情境 A", "情境 B", "情境 C", "情境加權"], 2): RC.cell(r + 10, j, h).font = BOLD
RC.cell(r + 10, 1, "項目")
_rows = ["SBC 占營收（In 頁 sbc_r；只作對照，不進模型）", "加回現值（十億日圓）", "DCF（股票薪酬加回）每股價值（評價日，日圓）", "DCF（股票薪酬加回）目標價（目標時點，日圓）", "主 DCF 目標價（對照，日圓）", "差額：加回 − 主 DCF（日圓）"]
RCR["sbc_a"] = r + 11; s0 = r + 11
for i_, lab_ in enumerate(_rows): RC.cell(s0 + i_, 1, lab_)
for j_, X in enumerate("ABC"):
    col = "BCD"[j_]; fr_ = FC_[X]
    pv_terms = "+".join(f"Val!{c}{fr_['rev']}/(1+Val!$B${VR['wacc']})^Val!{c}{fr_['t']}" for c in "GIJKLM")
    RC[f"{col}{s0}"] = "=sbc_r"
    RC[f"{col}{s0+1}"] = f"=sbc_r*(1-tax)*({pv_terms}+Val!M{fr_['rev']}*(1+Val!$B${VR['g']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})/(1+Val!$B${VR['wacc']})^Val!N{fr_['t']})"
    RC[f"{col}{s0+2}"] = f"=(Val!B{fr_['eq']}+{col}{s0+1})*1000/Val!B{VR['sh_t']}"
    RC[f"{col}{s0+3}"] = f"=MAX(0,{col}{s0+2}*(1+Val!$B${VR['ke']})^Val!$B${VR['tau']}-Val!$B${VR['dps_t']})"
    RC[f"{col}{s0+4}"] = f"=Val!B{fr_['vt']}"
    RC[f"{col}{s0+5}"] = f"={col}{s0+3}-{col}{s0+4}"
    for k_, f_ in enumerate(["0.0%", "#,##0.0", "#,##0.00", "#,##0.00", "#,##0.00", "#,##0.00"]): RC[f"{col}{s0+k_}"].number_format = f_
for k_ in (3, 4, 5):
    RC[f"E{s0+k_}"] = f"=tp_wA*B{s0+k_}+tp_wB*C{s0+k_}+tp_wC*D{s0+k_}"; RC[f"E{s0+k_}"].number_format = "#,##0.00"
RCR["sbc_n"] = 6
RCR["dom_h"] = r + 18
RC.cell(r + 18, 1, "11. 主導變數反解：使加權目標價＝現價所需的值（整本重算割線法；原則第 4 條；不是評等門檻）").font = BOLD
for j, h in enumerate(["基準值", "反解值", "單位", "說明"], 2): RC.cell(r + 19, j, h).font = BOLD
KREQ = json.load(open(A.kreq, encoding="utf-8")) if A.kreq and os.path.exists(A.kreq) else None
for i_, row_ in enumerate(KREQ["rows"] if KREQ else []):
    RC.cell(r + 20 + i_, 1, row_["label"])
    for j, v in enumerate([row_["base"], row_["solved"], row_["unit"], row_["note"]], 2): RC.cell(r + 20 + i_, j, v)
RCR["kreq_a"] = r + 20; RCR["kreq_n"] = len(KREQ["rows"]) if KREQ else 0
FP = hashlib.sha256((BUILD_ID + json.dumps([(k, str(IN.cell(rr, 5).value)) for k, rr in sorted(IN_ROW.items())], ensure_ascii=False)).encode()).hexdigest()[:12]
BUILD_ID = f"nec-{VER}-{FP}"
if KREQ: RC.cell(r + 20 + RCR["kreq_n"], 1, "反解結果對應輸入指紋 " + str(KREQ["fingerprint"]) + "；" + ("與本檔一致" if KREQ["fingerprint"] == FP else "與本檔不一致（過期，須重跑）"))
RC.column_dimensions["A"].width = 70; RC.column_dimensions["F"].width = 90
# ===================================== Sens
SE["A1"] = "Sens — 敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列與情境權重不列（三情境本身就是情境分析）。"
SE["A2"] = "token 價格層級與額外推論倍數的「高」案只動成本一邊，標「上界」；另列價格與成本聯動、模型組合案例、同業 P/S 取資料庫中位、相對倍數 ps_only 、psg_only 與現行相對值案例。"
SE.cell(3, 1, "build_id"); SE.cell(3, 4, BUILD_ID)
SE.cell(4, 1, "模型狀態"); SE.cell(4, 4, "CURRENT" if (SENS and SENS.get("fingerprint") == FP) else "STALE")
SE.cell(5, 1, "基準加權目標價（本檔）"); SE.cell(5, 4, f"=Val!B{VR['tp']}")
SE.cell(6, 1, "敏感度重算時的基準加權目標價"); SE.cell(6, 4, SENS["base_tp"] if SENS else None)
SE.cell(7, 1, "敏感度重算時的輸入指紋"); SE.cell(7, 4, SENS["fingerprint"] if SENS else None)
HDR_R = 9
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（日圓）", "投資建議"], 1): SE.cell(HDR_R, j, h).font = BOLD
SE_ROWS = []; SE_BY = {}
if SENS:
    rr = HDR_R + 1
    for case in SENS["cases"]:
        SE.cell(rr, 1, case["label"]); SE.cell(rr, 2, case["setting"]); SE.cell(rr, 3, case["side"]); SE.cell(rr, 4, case["tp"]); SE.cell(rr, 5, f"=D{rr}/$D$5-1")
        SE.cell(rr, 6, case["key"]); SE.cell(rr, 7, case["dcf"]); SE.cell(rr, 8, f"=G{rr}-Val!$B${VR['tpdcf']}"); SE.cell(rr, 9, case["rec"]); SE_ROWS.append(rr); SE_BY[(case["key"], case["side"])] = rr; rr += 1
    SE.cell(rr + 1, 1, "註：tp_wA／B／C（情境權重）與 auto／ret／proj 各情境列不列：三情境並列已涵蓋。")
SE_END = HDR_R + len(SE_ROWS)
# ===================================== Sources
SO["A1"] = "來源與版本"; SO.cell(2, 1, "項目"); SO.cell(2, 2, "內容")
for i, (a, b2) in enumerate([("Tokenomics 快照", f"{TK_VER}（data/tokenomics_snapshot_v22.6.json）；名稱：IF_TaskLen、IF_TaskTokFresh／Cached／Dec、IF_Price{{Fresh,Cached,Out}}_{{Terra,Sol,Astra}}、IF_TaskSucc_{{Terra,Sol,Astra}}"),
                              ("研究包", "software_ai/nec/data/research_nec.md、facts_nec.csv、segments.json"),
                              ("公司申報", "NEC 決算短信（FY3/26，2026-04-28）、有價證券報告書附註、2026-10-28 中間期決算說明資料與 Q&A、報告分部變更公告（2026-07-10）；WebFetch 摘要模型轉錄（非逐字人工核對）；2026-10-28 中間期決算短信本體未能取得"),
                              ("市場資料", "software_ai/data/px/" + PXF + "（NEC 收盤 " + PXS + "）；software_ai/data/" + MPF + "（日本 10 年期 rf " + RFD.isoformat() + "）；公司 1H27 平均匯率（決算說明資料 p.6，期間平均，維持原定義）；β：StockAnalysis 2026-11-15、Yahoo；StockAnalysis（統計頁與季度財報）、IRBANK、株探"),
                              ("同業倍數", "同業 P/S：software_ai/data/relmult_hist/out/" + PPF + "（價格日 " + _PSQ + "）；歷史相對倍數：software_ai/data/relmult_hist/out/nec.json（方法 " + RM_METHOD + "）；同業：Fujitsu、Hitachi、NRI、BIPROGY、NS Solutions、TIS"),
                              ("本版先驗", "未做")], 3):
    SO.cell(i, 1, a); SO.cell(i, 2, b2)
# ===================================== README
RD["A1"] = f'="NEC（6701）個股模型 {VER}｜資料截止 "&TEXT(data_date,"yyyy-mm-dd")&"｜成品日 {VDATE}｜股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"｜build_id {BUILD_ID}｜本版未做先驗"'
RD["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。"
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
EB = SC["B"]; BP = PR["B"]
RD["A3"] = (f'="命題：AI 進入 IT 服務後，按人力計價的營收＝AI 新專案增量 − 價格侵蝕（客戶分享生產力）− 推論成本；利潤再加省下的人力成本。情境 B 在 FY2032 的 AI 淨效果（營收口徑）為 "&TEXT(Thesis!M{EB["net"]},"0.0")&" 十億日圓（AI 新專案 "&TEXT(Thesis!M{EB["prj"]},"0.0")&" − 價格侵蝕 "&TEXT(Thesis!M{EB["ero"]},"0.0")&" − 推論成本 "&TEXT(Thesis!M{EB["inf"]},"0.00")&"），營業利益效果 "&TEXT(Thesis!M{EB["aiop"]},"0.0")&" 十億日圓；損益兩平所需價格保留率 "&TEXT(Thesis!M{EB["be"]},"0%")&"（基準 "&TEXT(ret_B,"0%")&"）。"')
RD["A4"] = f'="命題的可證偽指標：Domestic 非 GAAP 營業利益率（1H27 實績 "&TEXT(Thesis!D{MR["dom"]},"0.0%")&"）、BluStellar 營收占 Domestic IT 比重、每名交付人員的營收、AI 新專案營收占比；任何一項偏離基準區間即須重估。"'
RD["A5"] = (f'="投資建議（在價格保留率落在情境 A 到 C 區間、推論成本取 Tokenomics 市場價且不降價的基準假設下）："&{VB("rec")}&"；估值評等 "&{VB("tier")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 日圓，上檔空間 "&TEXT({VB("up")},"+0.0%;-0.0%")&"（現價 "&TEXT(px,"0")&" 日圓，"&TEXT(px_date,"yyyy-mm-dd")&"）；收支關卡（FY2027–FY2031 自由現金流扣股利合計，情境 B）"&TEXT({VB("gate")},"0.0")&" 十億日圓"')
RD["A6"] = (f'="二、DCF 目標價 "&TEXT({VB("tpdcf")},"0.00")&"、Comparable 目標價 "&TEXT({VB("tpcomp")},"0.00")&" 日圓；落差 "&TEXT({VB("gap_dcf_cmp")},"0")&" 日圓；DCF 隱含 P/S "&TEXT({VB("impl_ps")},"0.00")&" 倍對主腿有效 P/S "&TEXT({VB("ps_eff")},"0.00")&" 倍（同業中位 "&TEXT(ps_med,"0.00")&" × rel_mult "&TEXT(rm_adj,"0.00")&"），倍數差貢獻 "&TEXT({VB("gap_ps")},"0")&" 日圓；其餘來自股票薪酬、槓桿、時點（DCF 自評價日、Comparable 為目標時點）。"')
RD["A7"] = (f'="三、情境 B FY2027 營收 "&TEXT(Recon!B{RCR["rev27"]},"0.0")&" 十億日圓，公司指引 "&TEXT(Recon!C{RCR["rev27"]},"0.0")&"；非 GAAP 營業利益 "&TEXT(Recon!B{RCR["ng27"]},"0.0")&"，指引 "&TEXT(Recon!C{RCR["ng27"]},"0.0")&"（2026-10-28；Interested-party）；差 "&TEXT(Recon!B{RCR["gap"]},"0.0")&" 十億日圓，主要在 Domestic 營收基準（Recon 1b）；Sens 列 Domestic 2H27 基期下移兩案（下移延續到其後各年）。"')
RD["A8"] = (f'="推論成本：每任務推論成本（Tokenomics 市場價，Analogy）約 "&TEXT(Thesis!C{TKR["task"]},"0")&" 日圓，情境 B FY2032 推論成本僅 "&TEXT(Thesis!M{EB["inf"]},"0.00")&" 十億日圓；NEC 未揭露 token 量與代理任務量，每任務 token 取 Tokenomics 2 小時任務值（Analogy），額外倍數為 Assumed。"')
RD["A9"] = (f'="四、現價隱含 FY2032 營業利益率 "&TEXT(RevDCF!B{RVR["m1"]},"0.0%")&"（情境 B 為 "&TEXT(RevDCF!B{RVR["m0"]},"0.0%")&"）；永續價值占 EV 約 "&TEXT(Val!B{FC_["B"]["tvs"]},"0%")&"。"')
RD["A10"] = (f'="五、上檔空間 "&TEXT({VB("up")},"+0.0%;-0.0%")&"（DCF "&TEXT({VB("upd")},"+0.0%;-0.0%")&"、Comparable "&TEXT({VB("upc")},"+0.0%;-0.0%")&"）；Comparable 主腿 P/S 口徑（同業中位 "&TEXT(ps_med,"0.00")&"，價格日目標 "&TEXT(ps_q,"yyyy-mm-dd")&"、逾期 "&COUNTIF(Val!F{PS_A}:F{PS_B},"逾期")&" 家；× rel_mult "&TEXT(rm_adj,"0.00")&"（歷史 PS 與 PSG 兩讀數幾何平均，Derived）× 目標時點 TTM 營收 ÷ 股數）；現行相對值為 "&TEXT({VB("ps_now")},"0.00")&"，改用現行相對值的讀數 "&TEXT({VB("ref2")},"0.00")&" 日圓（不進加權）。"')
RD["A11"] = (f'="合理性關卡（G3，發布前）：DCF 目標價 ÷ 現價 "&TEXT({VB("tpdcf")}/px,"0.00")&"（界線 0.25 至 4）；EV（情境 B）"&TEXT(Val!B{FC_["B"]["ev"]},"0")&" 十億日圓"&IF(Val!B{FC_["B"]["ev"]}<0,"（為負）","（為正）")&"；評等 "&{VB("tier")}&"；FY2027 營收與指引差 "&TEXT(Recon!B{RCR["rev27"]}/Recon!C{RCR["rev27"]}-1,"+0.0%;-0.0%")&"，非 GAAP 營業利益率 "&TEXT(Recon!B{RCR["ng27"]}/Recon!B{RCR["rev27"]},"0.0%")&" 對指引 "&TEXT(Recon!C{RCR["ng27"]}/Recon!C{RCR["rev27"]},"0.0%")&"；"&IF(OR({VB("tpdcf")}/px<0.25,{VB("tpdcf")}/px>4,Val!B{FC_["B"]["ev"]}<0,{VB("tier")}="強力買進",{VB("tier")}="強力放空",ABS(Recon!B{RCR["rev27"]}/Recon!C{RCR["rev27"]}-1)>0.1,ABS(Recon!B{RCR["ng27"]}/Recon!B{RCR["rev27"]}-Recon!C{RCR["ng27"]}/Recon!C{RCR["rev27"]})>0.1),"有項目觸發，須診斷後才可發布（診斷見下方 A40）。","皆未觸發，無須另行診斷。")&" 費用率證據（G3-1）：IFRS 營業利益率 FY2024A "&TEXT(PL!C{BP["opm"]},"0.0%")&"、FY2025A "&TEXT(PL!D{BP["opm"]},"0.0%")&"、1H27 "&TEXT(PL!F{BP["opm"]},"0.0%")&"（FY2026A 含一次性項目）；各分部利益率基準持平於 FY2027E，規模經濟不足以拆固定與變動成本，上行由 Sens 區間涵蓋。"')
RD["A12"] = "v1.3 展示層"
RD["A13"] = (f'="NEC："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 日圓（上檔 "&TEXT({VB("up")},"+0.0%;-0.0%")&"）；本版未做先驗。"')
RD["A14"] = "本版要點"
RD["A15"] = "官方營收分部取 2026-04 新口徑（IT Services［Domestic、International］、Social Infrastructure［Aerospace／National Security、Submarine Systems、Network Infrastructure］、Others）；FY2025A 起為公司重編值，FY2024A 新口徑分部未找到。分部利益為公司定義的非 GAAP 營業利益，經調節表回到 IFRS。"
RD["A16"] = "命題以交付人員恆等式驅動 IT Services（Domestic＋International）；Social Infrastructure 與 Others 以成長路徑，無 AI 機制，三情境相同。International 含 CSG（軟體／BSS），恆等式對其為近似，隱含人數為上界。"
RD["A17"] = "推論成本只讀 Tokenomics v22.6 快照；NEC 無 token 或代理任務量揭露，每任務 token 與價格層級為 Analogy，額外倍數為 Assumed，待 AI供應鏈登錄。"
RD["A18"] = "未做事項：先驗；三層基準協調、Wattonomics 對照不適用；FY2024A 新口徑分部、財報後共識、數值利用率：未找到。"
RD["A19"] = (f'="DCF（股票薪酬加回）對照：目標價 "&TEXT(Recon!E{RCR["sbc_a"]+3},"0.00")&" 日圓（主 DCF "&TEXT(Recon!E{RCR["sbc_a"]+4},"0.00")&" 日圓，差額 "&TEXT(Recon!E{RCR["sbc_a"]+3}-Recon!E{RCR["sbc_a"]+4},"0.00")&" 日圓）；股票薪酬占營收 "&TEXT(sbc_r,"0.00%")&"（1H27 調節表），只作對照，不進加權目標價。"')
RD["A20"] = "市場資料日期"
RD["A21"] = (f'="現價 "&TEXT(px_date,"yyyy-mm-dd")&" 收盤"&IF(NETWORKDAYS(px_date,work_date)-1>2,"（距工作日 "&TEXT(work_date,"yyyy-mm-dd")&" 逾 2 個交易日：逾期）","")&"；無風險利率資料日 "&TEXT(rf_date,"yyyy-mm-dd")&IF(ABS(NETWORKDAYS(rf_date,px_date))-1>2,"（逾期）","（與現價日相差不逾 2 個交易日）")&"；同業 P/S 價格日目標 "&TEXT(ps_q,"yyyy-mm-dd")&"，逾期 "&COUNTIF(Val!F{PS_A}:F{PS_B},"逾期")&" 家；股數取 2026-09-30 流通股並扣 2026-12-15 公告的公開收購買回，資產負債表取 2026-09-30。"')
RD["A22"] = (f'="主要失效條件（可觀察）：Domestic 非 GAAP 營業利益率跌破 "&TEXT(Thesis!D{MR["dom"]}-0.02,"0.0%")&"（1H27 為 "&TEXT(Thesis!D{MR["dom"]},"0.0%")&"）；價格保留率實際低於損益兩平 "&TEXT(Thesis!M{EB["be"]},"0%")&"；AI 新專案占營收低於情境 C 的 "&TEXT(proj_C,"0.0%")&"；BluStellar 營收占比停滯。"')
RD["A23"] = "風險登錄"
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"], 1): RD.cell(24, j, h)
for i, rk in enumerate([("客戶要求分享 AI 生產力（價格保留率下降）", "是", "ret 三情境", "Domestic 營收與營業利益年增差"), ("自動化取代工時", "是", "auto 三情境", "交付人員數、營收／人"), ("推論成本侵蝕", "是", "Tokenomics 市場價與倍數", "推論成本占營收"),
                        ("CSG 整合與海外併購（攤銷、減損）", "部分", "M&A 攤銷與一次性費用列於調節項（ama_y、str_2h）；CSG 軟體營收未單獨建模", "M&A 攤銷、減損公告、International 營業利益"), ("防衛與海纜訂單、Social Infrastructure 虧損改善", "部分", "成長路徑與利益率路徑，無 AI 機制，三情境相同", "Aerospace 與 Submarine 訂單餘額")], 25):
    for j, v in enumerate(rk, 1): RD.cell(i, j, v)
RD.cell(31, 1, "工作表：README、In、Hist、Q、Thesis、PL、CF、Val、RevDCF、Recon、Sens、Sources")
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"], 1): RD.cell(33, j, h)
for i, rk in enumerate([("Thesis", "util、hrs_y、rate0、c_head、sav_r、auto／ret／proj_A／B／C、inf_mult、tk_tier", "隱含人數、AI 淨效果、損益兩平價格保留率、推論成本", "人數 × 利用率 × 工時 × 單價 → 營收；侵蝕、新專案、推論成本 → 淨效果"),
                        ("PL", "gv_28／32、gi_*、ag_*、sg_*、mpers、adj_oi、ama_y、tax、fin_net", "分部營收、非 GAAP 營業利益、IFRS 營業利益、淨利、EPS", "分部營收 × 利益率路徑 ＋ AI 效果 → 非 GAAP 合計 → 調節 → IFRS 營業利益 → 淨利"),
                        ("Val", "rf、beta_raw、erp、g_tv、w_dcf、ps_med、rm_adj", "WACC、DCF、Comparable、加權目標價、評等", "FCFF 折現＋同業中位 P/S × 相對倍數 × TTM 營收 → 加權"),
                        ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")], 34):
    for j, v in enumerate(rk, 1): RD.cell(i, j, v)
RD["A41"] = (f'="一、最弱的輸入是相對倍數 "&TEXT(rm_adj,"0.00")&"（近 20 季 PS 與 PSG 兩讀數的幾何平均；PS 相對值五年來由約 0.4 升到約 0.9，中位落在上升途中）。評等分界在 "&TEXT({VB("rm_flip")},"0.00")&"：高於它是中立，低於它是放空。只用 PS 讀數 "&TEXT(rm_ps,"0.00")&"，加權 "&TEXT({VB("alt_ps")},"#,##0")&" 日圓、"&{VB("alt_ps","D")}&"；改用最近八季中位 "&TEXT(rm_8q,"0.00")&"，加權 "&TEXT({VB("alt_8q")},"#,##0")&" 日圓、"&{VB("alt_8q","D")}&"；只看 DCF 為"&{VB("alt_dcf","D")}&"、只看同業比較為"&{VB("alt_comp","D")}&"。"')
RD["A39"] = "版本沿革：v0.4（2026-12-29）Gemini 稽核第 29 批修正：股權價值補上非營業權益投資 197.54 十億日圓、扣已除權未付的中間股利 26.595、租賃負債改用 2026-09-30 的 177.656、RSU 不再與信託持股重複計算；Tokenomics 快照升 v22.6。v0.3（2026-12-24）目標價檢查修正：滾入公開收購買回 32.559 百萬股（1,127 億日圓）、同業比較不再扣非控制權益並改用基本股數、DCF 扣租賃利息、富士通歷史倍數更正、NEC 歷史倍數補 2026-09-30 一季（PSG 有效點達 12，係數改為 PS 與 PSG 兩讀數平均）、新增評等對照列。v0.1（2026-11-29）首版；依第二批個股模型工作單（G11）建置；未做先驗。v0.2（2026-12-03）G14 全批更新：現價日、rf、同業 P/S 換到 2026-12-02 並改讀共用資料檔；終值折現年數量測＝已是 FY2032 年底，未改；截至 2026-12-02 無新季度實績，財報未滾入。"
_kb = RCR["kreq_a"] + 2
_rD = SE_BY.get(("dom_2h_dn", "高")); _rL = SE_BY.get(("dom_2h_dn", "低"))
_dom = ('&"Domestic 2H27 基期下移（Sens；下移延續到其後各年）：取指引隱含值 加權目標價 "&TEXT(Sens!D%d,"0")&"（"&TEXT(Sens!E%d,"+0.0%%;-0.0%%")&"）、DCF "&TEXT(Sens!G%d,"0")&"、建議 "&Sens!I%d&"；2H27 扣 100 十億日圓 加權目標價 "&TEXT(Sens!D%d,"0")&"（"&TEXT(Sens!E%d,"+0.0%%;-0.0%%")&"）、DCF "&TEXT(Sens!G%d,"0")&"、建議 "&Sens!I%d&"。基準不改。"' % (_rD, _rD, _rD, _rD, _rL, _rL, _rL, _rL)) if _rD and _rL else ""
RD["A40"] = (f'="合理性關卡診斷（G3）：Comparable 目標價 "&TEXT({VB("tpcomp")},"0")&" 日圓低於 DCF "&TEXT({VB("tpdcf")},"0")&" 日圓。主腿 rel_mult（歷史兩讀數幾何平均）"&TEXT(rm_adj,"0.00")&" 對本公司現行相對值 "&TEXT({VB("ps_now")},"0.00")&"：這個差距分不出來是 NEC 相對同業的基本面轉好已被市場定價，還是 P/S 重估過頭。"'
             f'&"同期 IFRS 營業利益率由 "&TEXT(Hist!C{HR["oi"]}/Hist!C{HR["rev"]},"0.0%")&"（FY2022）升到 "&TEXT(Hist!G{HR["oi"]}/Hist!G{HR["rev"]},"0.0%")&"（FY2026），"'
             f'&"能把兩者分開的獨立證據（同業同期利益率、NEC 相對同業的利益率差）未取得，結論停在「分不出來」。"'
             f'&"對照讀數（不進基準）：rel_mult＝最近 8 季中位 "&TEXT(rm_8q,"0.00")&" 的 Comparable "&TEXT({VB("ref3")},"0")&" 日圓；現行相對值 "&TEXT({VB("ref2")},"0")&" 日圓；rel_mult＝1.00 "&TEXT({VB("ref1")},"0")&" 日圓。"'
             f'&"DCF 端 β "&TEXT(beta,"0.00")&"（原始 0.32、0.34 兩來源各自 Blume 調整後取中位）使 WACC 僅 "&TEXT({VB("wacc")},"0.0%")&"，終值占 EV "&TEXT(Val!B{FC_["B"]["tvs"]},"0%")&"；"'
             f'&"β 高案取富士通原始 0.74（同業參照）見 Sens；原始 β（兩來源同值）約 "&TEXT(Recon!C{_kb},"0.00")&" 以上時評等翻放空（Recon 第 11 節）。"' + _dom)
# ===================================== 套用 In 版面、樣式與輸出
import apply_in_layout
apply_in_layout.apply(wb, VER, VDATE)
for name, rng in (("PL_hdr", f"PL!$C${PR['B']['hdr']}:$M${PR['B']['hdr']}"),): wb.defined_names[name] = DefinedName(name, attr_text=rng)
wb.save(A.out)
rowmap = {"IR": IN_ROW, "TR": TR, "SC": SC, "PR": {k: v for k, v in PR.items() if k != "IS"}, "IS": PR["IS"], "VR": VR, "FC": FC_, "RVR": RVR, "RCR": RCR, "CR": CR, "TKR": TKR, "MR": MR, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "HDR_R": HDR_R, "BUILD_ID": BUILD_ID, "FP": FP, "GATE": GATE, "HR": HR}
if os.environ.get("ROWMAP"): json.dump(rowmap, open(os.environ["ROWMAP"], "w"), ensure_ascii=False, indent=1, default=str)
print("built", A.out, BUILD_ID)
