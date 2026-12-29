# Samsung SDS（018260）個股模型 v0.1（原型 L 按人力計價 ＋ 雲端用量驅動 ＋ 物流轉手；命題＋官方營收分部 → 損益表）。
# 金額十億韓元（₩B）；每股韓元；股數百萬股；曆年制（FY2026＝2026-01～12）；K-IFRS。
# 用法：python3 build_samsungsds.py raw.xlsx [--sens sens.json] [--kreq kreq.json] [--set 鍵=值 ...]；再以 LibreOffice 重算（make_v01.sh）。本版未做先驗。
import sys, os, json, argparse, hashlib, datetime, statistics, re, importlib.util
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE); sys.path.insert(0, os.path.join(HERE, "..", "..", "tools", "in_layout"))
import facts_samsungsds as FN
ap = argparse.ArgumentParser(); ap.add_argument("out"); ap.add_argument("--sens"); ap.add_argument("--kreq"); ap.add_argument("--set", action="append", default=[])
A = ap.parse_args(); OVR = {k: float(v) for k, v in (s.split("=", 1) for s in A.set)}
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7"); KEY = PatternFill("solid", fgColor="FFF2CC")
VER = "v0.5"; VDATE = "2026-12-29"
# G14：市場輸入一律在建置時讀共用資料檔（不寫死）：現價與匯率、rf（software_ai/data/tools/px.py）、同業現價 P/S、歷史相對倍數（方法 v2）
DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(DATA, "tools", "px.py")); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXC, RFC, FXC = PX.close("SAMSUNGSDS"), PX.rf("KR"), PX.fx("USDKRW")
PXD = datetime.date.fromisoformat(PXC["date"]); RFD = datetime.date.fromisoformat(RFC["date"]); PXS = PXD.isoformat()
PXF = "closes_%s.csv" % PX.DATE; PPF = "peer_ps_%s_samsungsds.json" % PX.DATE; MPF = "market_params_%s.json" % PX.DATE
def _bid():
    h = hashlib.sha256()
    for fn in ["build_samsungsds.py", "facts_samsungsds.py", os.path.join("data", "tokenomics_snapshot_v22.6.json")]: h.update(fn.encode()); h.update(open(os.path.join(HERE, fn), "rb").read())
    return f"samsungsds-{VER}-{h.hexdigest()[:10]}"
BUILD_ID = _bid()
_TKJ = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8")); TK = _TKJ["items"]; TK_VER = _TKJ["source"]["version"]
SENS = json.load(open(A.sens, encoding="utf-8")) if A.sens and os.path.exists(A.sens) else None
wb = openpyxl.Workbook()
def hdr(ws, row, labels, c0=1):
    for j, h in enumerate(labels, c0): c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
def T(s):   # 公式內字串常值：每段 ≤ 250 字元，以 & 串接（G11 第 8 條）
    s = s.replace('"', '""'); parts = [s[i:i + 240] for i in range(0, len(s), 240)] or [""]
    return "&".join(f'"{p}"' for p in parts)
def FM(*parts): return "=" + "&".join(p[1:] if p.startswith("\x01") else T(p) for p in parts)
def X(e): return "\x01" + e   # 標記為公式片段
YK = ["23", "24", "25", "1H", "2H", "26", 27, 28, 29, 30, 31, 32]
class _C(dict):
    def __missing__(self, k): return k
COL = _C(zip(YK, "CDEFGHIJKLMN"))
YH = {"23": "FY2023A", "24": "FY2024A", "25": "FY2025A", "1H": "1H26A", "2H": "2H26E", "26": "FY2026E", 27: "FY2027E", 28: "FY2028E", 29: "FY2029E", 30: "FY2030E", 31: "FY2031E", 32: "FY2032E"}
FCOL = "IJKLMN"; NOTE_C = 15
def put(ws, r, label, unit, vals, fmt="#,##0.0", note=None, bold=False):
    ws.cell(r, 1, label); ws.cell(r, 2, unit)
    if bold: ws.cell(r, 1).font = BOLD
    for p, v in vals.items():
        c = ws[f"{COL.get(p, p)}{r}"]; c.value = v; c.number_format = fmt
        if isinstance(v, (int, float)): c.font = BLUE
    if note: ws.cell(r, NOTE_C, note)
def head(ws, r, label="項目"): hdr(ws, r, [label, "單位"] + [YH[k] for k in YK] + ["說明"])
def widths(ws, a=58):
    ws.column_dimensions["A"].width = a; ws.column_dimensions["B"].width = 10
    for c in "CDEFGHIJKLMN": ws.column_dimensions[c].width = 11
    ws.column_dimensions["O"].width = 80
RD = wb.active; RD.title = "README"
IN = wb.create_sheet("In"); HS = wb.create_sheet("Hist"); Q = wb.create_sheet("Q"); TH = wb.create_sheet("Thesis"); PL = wb.create_sheet("PL"); CF = wb.create_sheet("CF")
V = wb.create_sheet("Val"); RV = wb.create_sheet("RevDCF"); RC = wb.create_sheet("Recon"); SE = wb.create_sheet("Sens"); SO = wb.create_sheet("Sources")
G = lambda x: None if x is None else x / 1000.0
# ===================================== Hist（歷史財務；原則第 10 節第 14 條）
HS["A1"] = ("Hist — 歷史財務（₩B；每股韓元；股數百萬股）。年度 C–G＝FY2021A–FY2025A（曆年制）；H＝1H25；I＝1H26；J＝3Q25（FY2025 − 1H25 − 4Q25，Derived）；K–N＝4Q25、1Q26、2Q26、3Q26。"
            "年度損益與現金流為 S&P Global 經 StockAnalysis（第二來源），營收與營業利益以公司新聞稿為主；DART 本環境無法讀取，未逐格核對。")
HCOLS = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "1H25A", "1H26A", "3Q25（Derived）", "4Q25A", "1Q26A", "2Q26A", "3Q26A"]
hdr(HS, 3, ["項目", "單位"] + HCOLS + ["標記", "來源", "來源誘因"])
HL = "CDEFGHIJKLMN"   # Hist 欄：C..G 年度、H 1H25、I 1H26、J 3Q25、K 4Q25、L 1Q26、M 2Q26、N 3Q26
HR = {}; r = 4
def hrow(key, label, unit, vals, fmt="#,##0.000", tag="Verified", src="", inc=""):
    global r
    HR[key] = r; HS.cell(r, 1, label); HS.cell(r, 2, unit)
    for c, v in zip(HL, vals):
        if v is not None:
            x = HS[f"{c}{r}"]; x.value = v; x.number_format = fmt
            if isinstance(v, (int, float)): x.font = BLUE
    HS.cell(r, 15, tag); HS.cell(r, 16, src); HS.cell(r, 17, inc); r += 1
def hsec(t):
    global r
    HS.cell(r, 1, t).font = BOLD; r += 1
def sub(a, b): return None if (a is None or b is None) else a - b
QT = FN.QTR; H1 = FN.H1
def lay(ann, h1=(None, None), q3_25=None, q=(None, None, None, None)):  # 年度 5 + 1H25 + 1H26 + 3Q25 + 4 季
    return list(ann) + [h1[0], h1[1], q3_25] + list(q)
SRC_A = "公司新聞稿（FY2021–FY2025、各季）為主；損益、現金流、資產負債表細項為 StockAnalysis（S&P Global）第二來源；見 facts_samsungsds.csv"
hsec("A. 合併損益、現金流（K-IFRS；曆年制）")
for k, nm, fmt in [("rev", "營收", "#,##0.000"), ("cogs", "營業成本", "#,##0.000"), ("gp", "毛利", "#,##0.000"), ("oi", "營業利益（公司新聞稿口徑）", "#,##0.000"), ("pbt", "稅前利益", "#,##0.000"),
                   ("tax", "所得稅", "#,##0.000"), ("nit", "當期淨利（含非控制權益）", "#,##0.000"), ("ni", "歸屬母公司淨利", "#,##0.000"), ("eps", "基本 EPS", "#,##0.00"),
                   ("da", "折舊攤銷（含使用權資產）", "#,##0.000"), ("ocf", "營業活動現金流", "#,##0.000"), ("cx_p", "資本支出：有形資產", "#,##0.000"), ("cx_i", "資本支出：無形資產", "#,##0.000"),
                   ("div", "股利支付（含非控制股利）", "#,##0.000"), ("lease", "租賃負債本金償還（無有息借款，視為租賃本金）", "#,##0.000"), ("cash", "現金及約當現金＋短期金融商品（期末）", "#,##0.000")]:
    vals, _, _ = FN.ANN[k] if k in FN.ANN else (FN.ANN["ni"][0], 0, 0)
    sc = (lambda x: x) if k == "eps" else G
    if k == "nit":
        h1 = (None, G(sum(QT["nit"][1:3]))); q3 = None; qq = [G(x) for x in QT["nit"]]
    elif k in ("rev", "oi", "ni"):
        h1 = (G(H1[k][0]), G(H1[k][1])); q3 = G(FN.ANN[k][0][4] - H1[k][0] - QT[k][0]) if k != "ni" else None; qq = [G(x) for x in QT[k]]
    else:
        h1 = (None, None); q3 = None; qq = [None] * 4
    hrow(k, nm, "韓元" if k == "eps" else "₩B", lay([sc(x) for x in FN.ANN[k][0]], h1, q3, qq), fmt, "Verified", SRC_A,
         "" if True else "")
HS.cell(HR["nit"], 17, "")
hsec("B. 分部外部營收（公司新聞稿；分部合計等於合併營收，差 ≤ 0.05 為新聞稿取到 0.1 十億的四捨五入）")
def segrow(k):
    a = [G(x) for x in FN.SEGX[k]]; h = (G(H1[k][0]), G(H1[k][1])); q3 = G(FN.SEGX[k][4] - H1[k][0] - QT[k][0]) if None not in FN.SEGX[k][1:] else None
    return lay(a, h, q3, [G(x) for x in QT[k]])
hrow("it", "IT Services（含 Cloud）", "₩B", segrow("it"), src="公司新聞稿（FY2021–FY2025；各季）；4Q25 為 FY2025 減前三季（Derived）")
hrow("cloud", "其中 Cloud（Samsung Cloud Platform＋MSP；FY2021 未揭露）", "₩B", segrow("cloud"), src="同上；3Q26 雲端 796.1 與 CSP＋MSP 690.8 差 105.3 分不出來（推測為 SaaS／生成式 AI，未證實；CSP、MSP 金額為 ZDNet 轉引 LS 證券，Interested-party）")
hrow("log", "Logistics（物流）", "₩B", segrow("log"), src="同上")
r_it, r_cl = HR["it"], HR["cloud"]
HR["siito"] = r; HS.cell(r, 1, "其中 SI＋ITO（＝IT Services − Cloud）"); HS.cell(r, 2, "₩B")
for c in "DEFGHIJKLMN": HS[f"{c}{r}"] = f"={c}{r_it}-{c}{r_cl}"; HS[f"{c}{r}"].number_format = "#,##0.000"
HS.cell(r, 15, "Derived"); HS.cell(r, 16, "IT Services 減 Cloud"); r += 1
hsec("C. 分部營業利益（只有物流為公司揭露；IT Services＝合併減物流，Derived；2Q26、3Q26 為媒體轉述公司資料，Interested-party）")
LO = FN.LOGOI
hrow("oi_log", "營業利益：Logistics", "₩B", [None, None, None, G(LO["FY2024"]), G(LO["FY2025"]), None, None, None, None, None, G(0.015 * QT["log"][2]), G(FN.Q3_26["log_oi"])], tag="Interested-party",
     src="FY2025 公司新聞稿 130.0（−6.2%）；FY2024 回推；2Q26＝營業利益率 1.5% × 營收（Derived）；3Q26 39.6（ZDNet 引公司資料）", inc="FY2024／FY2025 為公司新聞稿（Verified 等級，同列混標為 Interested-party 保守）；2Q26、3Q26 為媒體轉述的公司資料，口徑未經查核")
hrow("oi_it", "營業利益：IT Services（＝合併 − 物流）", "₩B", [None, None, None, G(FN.ANN["oi"][0][3] - LO["FY2024"]), G(FN.ANN["oi"][0][4] - LO["FY2025"]), None, None, None, None, None, G(0.115 * QT["it"][2]), G(FN.Q3_26["it_oi"])], tag="Interested-party",
     src="合併營業利益減物流（Derived）；2Q26＝營業利益率 11.5% × 營收；3Q26 201.4（ZDNet 引公司資料）；1Q26 分部營業利益未找到", inc="同上")
hsec("D. 資產負債表與股數（StockAnalysis／S&P Global 季表）：2026-06-30 填在 1H26A 欄、2026-09-30 填在 3Q26A 欄（v0.3 補；現金＋短期金融商品與總資產已與公司 3Q26 IR 簡報互證）")
HB = {}
for k, nm, v, u in [("cash", "現金及約當現金", G(FN.BS26["cash"]), "₩B"), ("sti", "短期金融商品", G(FN.BS26["sti"]), "₩B"), ("lti", "長期金融商品（金融資產 307.4＋關聯企業 145.48；非營業投資）", G(FN.BS26["lti"]), "₩B"),
                    ("lease_c", "租賃負債：流動", G(FN.BS26["lease_cur"]), "₩B"), ("lease_l", "租賃負債：非流動", G(FN.BS26["lease_lt"]), "₩B"), ("ltdebt", "長期借款與公司債帳面（推定即 KKR 可轉債負債成分；無其他有息借款）", G(FN.BS26["ltdebt"]), "₩B"),
                    ("nci", "非控制權益", G(FN.BS26["nci"]), "₩B"), ("eqc", "歸屬母公司權益", G(FN.BS26["eq_common"]), "₩B"), ("sh_out", "流通股數（資料商申報日股數）", FN.BS26["sh_out"], "百萬股"), ("sh_iss", "發行股數", FN.BS26["sh_issued"], "百萬股")]:
    _kk = {"lease_c": "lease_cur", "lease_l": "lease_lt", "eqc": "eq_common", "sh_iss": "sh_issued"}.get(k, k)
    v3 = FN.BS3Q[_kk] if u == "百萬股" else G(FN.BS3Q[_kk])
    HB[k] = r; hrow("b_" + k, nm, u, [None] * 6 + [v] + [None] * 4 + [v3], "#,##0.0000" if u == "百萬股" else "#,##0.000", "Verified", "StockAnalysis 季資產負債表（S&P Global；2026-06-30、2026-09-30）；9-30 現金＋短期金融商品 7,279.9 對公司 3Q26 IR 簡報 Cash 7,280", "")
hsec("E. 可轉換債券（KKR；第 24 回私募，2026-04 發行）與其他公司揭露（Interested-party 為公司或媒體轉述）")
HO = {}
for k, nm, v, u, tg, inc in [("cb_face", "可轉債面額", G(FN.CB["face"]), "₩B", "Verified", ""), ("cb_px", "轉換價", FN.CB["conv_px"], "韓元", "Verified", ""), ("cb_sh", "轉換股數", FN.CB["conv_sh"], "百萬股", "Verified", ""),
                             ("cb_cpn", "票面利率", FN.CB["coupon"], "比率", "Verified", ""), ("rel", "關係人營收占合併營收（FY2025）", FN.OTHER["rel_cons"], "比率", "Derived", ""),
                             ("rel_p", "關係人營收占合併營收（FY2024）", 0.803, "比率", "Derived", ""), ("rel_sep", "內部交易占個別報表營收（FY2025）", FN.OTHER["rel_sep"], "比率", "Derived", ""),
                             ("se_sh", "三星電子占個別報表營收（FY2025；單一客戶）", FN.OTHER["se_share"], "比率", "Derived", ""),
                             ("mw0", "AI 基礎設施容量：現況（2026-07）", FN.OTHER["mw_now"], "MW", "Interested-party", "管理層展示 AI 投資進度的誘因；容量與年營收目標未經查核"),
                             ("mw29", "AI 基礎設施容量：2029 年目標", FN.OTHER["mw_2029"], "MW", "Interested-party", "同上"), ("mw31", "AI 基礎設施容量：2031 年目標（含 DBO）", FN.OTHER["mw_2031"], "MW", "Interested-party", "同上"),
                             ("dbo_mw", "DBO 累計容量目標（2031）", FN.OTHER["dbo_mw_2031"], "MW", "Interested-party", "同上"), ("dbo_rev", "DBO 達成後年營收（以上）", G(FN.OTHER["dbo_rev_2031"]), "₩B", "Interested-party", "同上"),
                             ("ai_inv", "AI 中長期投資計畫（至 2031；含資本支出、股權投資、DBO）", G(FN.OTHER["ai_inv_total"]), "₩B", "Interested-party", "同上"), ("ai_infra", "其中 AI 基礎設施", G(FN.OTHER["ai_inv_infra"]), "₩B", "Interested-party", "同上")]:
    HO[k] = r; hrow("o_" + k, nm, u, [None] * 6 + [v], "#,##0.0000" if u in ("百萬股", "比率") else "#,##0.000", tg,
                    {"cb_face": "媒體引公司公告（스마트투데이、Korea Herald 2026-04）；公告原文未取得", "rel": "媒體轉引 DART（Daum 2026-04-17；11.3712 兆 ÷ 13.9299 兆），第二來源，DART 原文未讀取", "rel_p": "同上（前期）", "rel_sep": "CEO스코어데일리 2026-06-23", "se_sh": "同上"}.get(k, "公司法說與新聞稿（經媒體轉述）"), inc)
HS.column_dimensions["A"].width = 60
for c in HL: HS.column_dimensions[c].width = 12
def H_(key, col): return f"Hist!${col}${HR[key]}"
# ===================================== In
IN["A1"] = "In — 輸入（藍字；基準欄 E 進主模型）。金額 ₩B；每股韓元；股數百萬股；曆年制。標記：Verified／Interested-party／Analogy／Assumed／Derived（Analogy、Assumed 給低／高區間）"
IN["A2"] = '="資料截止日 "&TEXT(data_date,"yyyy-mm-dd")&"；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"；評價日（最近資產負債表日）"&TEXT(val_date,"yyyy-mm-dd")&"；目標時點 "&TEXT(tp_date,"yyyy-mm-dd")&"（股價基準日＋12 個月）。黃底＝判斷題。"'
hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "說明", "來源誘因（Interested-party 列）"])
ROWS = []
def sec(t): ROWS.append(("sec", t))
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, item, unit, lo, base, hi, tag, src, note="", judg=False, inc=None): ROWS.append(_tdb.own_row((key, item, unit, lo, base, hi, tag, src, note, judg, inc), __file__, has_src2=False))
P = FN.OTHER
_RM = json.load(open(os.path.join(HERE, "..", "data", "relmult_hist", "out", "samsungsds.json"), encoding="utf-8")); _G = _RM["groups"]["all"]; RM_METHOD = _RM["method_version"].split("（")[0]
_PJ = json.load(open(os.path.join(HERE, "..", "data", "relmult_hist", "out", PPF), encoding="utf-8"))
_PN = _PJ["companies"]["samsungsds"]["groups"]["all"]; _PSQ = _PJ["as_of"]; PSPEERS = []
_stale = {x.split("(")[0]: x.split("(")[1].rstrip(")") for x in _PN["stale"]}
for _k, _v in _PN["peers"].items(): PSPEERS.append((_k, _stale.get(_k, _PSQ), float(_v), PPF))
assert len(PSPEERS) == 8 and abs(statistics.median([x[2] for x in PSPEERS]) - _PN["peer_median_ps"]) < 1e-9
PS_DB = _PN["db_last_quarter"]["median"]; OWN_PS = _PJ["companies"]["samsungsds"]["own_ps"]
assert _G["geo_base"] == _G["ps_reading"] and _G["psg_reading_ref_only"] is not None
CS = "公司管理層（法說、新聞稿、目標；經媒體轉述）：維持市場信心與展示成長的誘因，口徑由公司定義，未經查核"
sec("A. 日期、現價、股數與資產負債")
inp("data_date", "資料截止日（最晚輸入：現價 %s 收盤）" % PXS, "日期", None, PXD, None, "Derived", "software_ai/data/px/%s（現價 %s 收盤）；財報實績最新為 3Q26 新聞稿（2026-10-30）" % (PXF, PXS))
inp("px_date", "股價基準日（現價日）", "日期", None, PXD, None, "Verified", "software_ai/data/px/%s 代號 SAMSUNGSDS（Yahoo Finance 018260.KS 日線收盤，未還原股利；單一來源）" % PXF, "v0.1 現價 201,500（2026-11-27，eToday）；本版改讀全批統一資料檔")
inp("val_date", "評價日（最近資產負債表日 2026-09-30）", "日期", None, datetime.date(2026, 9, 30), None, "Verified", "StockAnalysis 季資產負債表（S&P Global；2026-09-30）；與公司 3Q26 IR 簡報互證", "v0.2 為 2026-06-30；v0.3 前移一季：DCF 的 2H26E 欄扣除 3Q26 已實現 FCFF（q3_fcff），只折現 4Q26E")
inp("work_date", "工作日（本版製作日；逾期判斷基準）", "日期", None, datetime.date(2026, 12, 29), None, "Derived", "v0.5 製作日")
inp("rf_date", "無風險利率資料日（全批統一值）", "日期", None, RFD, None, RFC["tag"], "software_ai/data/%s px.rf(\"KR\")：Trading Economics 南韓 10 年期公債頁（%s）" % (MPF, RFD.isoformat()), "單一來源，非官方收盤（未取得韓國銀行 ECOS 或 KOFIA）", inc="資料商頁面：非官方收盤；單一來源")
inp("sbc_r", "股票薪酬占營收（DCF 加回對照用）", "%", 0.0, 0.0, 0.01, "Assumed", "三星 SDS 2026 年第 3 季連結檢閱報告書（2026-11-17）附註 30：前三季 0.506 十億韓元，全部來自子公司 Emro，約占營收 0.005%，以 0 計；區間 0～1.0%：上限為判斷，非觀測值", "只作對照，不進模型；高案（1.0%）的 DCF 加回讀數見 README")
inp("psg_ref", "PSG 讀數（有效點 7 < 12，不進基準）", "倍", None, _G["psg_reading_ref_only"], None, "Derived", "relmult_hist/out/samsungsds.json psg_reading_ref_only", "只作對照，不進模型")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "原則第 10 節第 26 條")
inp("px", "現價（%s 收盤，韓元）" % PXS, "韓元", None, PXC["close"], None, "Verified", "software_ai/data/px/%s 代號 SAMSUNGSDS（Yahoo Finance 018260.KS 日線收盤，未還原股利；單一來源）" % PXF, "v0.1 為 201,500（2026-11-27，eToday 與 ETF쇼핑互證）；本版改讀全批統一資料檔")
inp("sh_out", "流通股數（2026-09-30）", "百萬股", None, f"={H_('b_sh_out','N')}", None, "Verified", "StockAnalysis 季資產負債表（S&P Global）", "三星 SDS 2026 年第 3 季連結檢閱報告書（2026-11-17）附註 19、28 互證：庫藏股 27,614 股、流通 77,350,186 股；母公司沒有股票酬勞計畫，子公司 Emro 的選擇權屬子公司少數股東")
inp("cash_0", "現金及約當現金（2026-09-30）", "₩B", None, f"={H_('b_cash','N')}", None, "Verified", "StockAnalysis 季資產負債表（S&P Global）")
inp("sti_0", "短期金融商品（2026-09-30）", "₩B", None, f"={H_('b_sti','N')}", None, "Verified", "同上")
inp("sti_k", "短期金融商品計入淨現金的比例（定存與有價證券性質，未逐項核對）", "比例", 0.5, 1, 1, "Assumed", "判斷；StockAnalysis 分類為短期金融商品", "低＝只計一半", judg=True)
inp("lti_0", "長期金融商品（2026-09-30）", "₩B", None, f"={H_('b_lti','N')}", None, "Verified", "StockAnalysis 季資產負債表（S&P Global）；組成見三星 SDS 2026 年第 3 季連結檢閱報告書（2026-11-17）附註 7、8：其他綜合損益金融資產 284.012（Dunamu 153.186、Anthropic 89.090、Mistral AI 15.711 等）＋損益金融資產 23.388＋關聯企業 145.480＝452.880 十億韓元", "保證金 87.648、相生基金存款 48.200 另列別的科目，不在這裡")
inp("lti_k", "長期金融商品加回股權價值的比例（DCF 規格第 3 節：持股或非營業資產才加回）", "比例", 0, 1, 1, "Assumed", "三星 SDS 2026 年第 3 季連結檢閱報告書（2026-11-17）附註 7、8：全部是股權投資與關聯企業，不是營運保證金，依規格全額加回；帳面值，未改按市價", "低＝不加回（v0.4 舊法，當時組成未查到）；權益法損益已不在 FCFF 內", judg=True)
inp("prop_inv", "投資性不動產（2026-09-30 帳面；非營業資產）", "₩B", None, 34.253, None, "Verified", "三星 SDS 2026 年第 3 季連結檢閱報告書（2026-11-17）附註 12", "當期沒有租金收入")
inp("pledge", "質押定存（2026-09-30；自現金扣除）", "₩B", None, 10.0, None, "Verified", "三星 SDS 2026 年第 3 季連結檢閱報告書（2026-11-17）附註 18", "提供擔保、不能動用")
inp("cb_face", "可轉換債面額（KKR；債務本金，未轉換時的債務）", "₩B", None, f"={H_('o_cb_face','I')}", None, "Verified", "媒體引公司公告（스마트투데이、Korea Herald 2026-04）", "2032-04-30 到期、票息 2.5%、六年鎖定、無重設；公告原文未取得")
inp("cb_px", "可轉債轉換價", "韓元", None, f"={H_('o_cb_px','I')}", None, "Verified", "同上", "基準股價的 118.265%")
inp("cb_sh", "可轉債轉換股數（面額 ÷ 轉換價）", "百萬股", None, f"={H_('o_cb_sh','I')}", None, "Verified", "同上", "占發行前已發行股數 8.76%")
inp("cb_cpn", "可轉債票面利率", "%", None, f"={H_('o_cb_cpn','I')}", None, "Verified", "同上")
inp("conv_on", "可轉債 if-converted 規則（1＝依檢定轉換：價內則股數加轉換股、債務不計；0＝視為債務面額、不加股；2＝一律轉換、不做檢定，Sens 案）", "開關", 0, 1, 1, "Assumed", "DCF 規格第 3 節、G2 第 4 條", "價內檢定：每股價值 > 轉換價才轉換；現價高於轉換價 180,000（現價見 px）", judg=True)
inp("cv_mkt", "現價下可轉債是否價內（1／0；用於 WACC 權重與 EPS）", "開關", None, "=IF(OR(conv_on=2,AND(conv_on=1,px>cb_px)),1,0)", None, "Derived", "現價與轉換價")
inp("lease_v", "租賃負債另加（基準 0：租賃成本已在 FCFF 內；高＝2026-09-30 流動＋非流動全額）", "₩B", 0, 0, f"={H_('b_lease_c','N')}+{H_('b_lease_l','N')}", "Assumed", "StockAnalysis 季資產負債表；口徑判斷", "G2-5：營業租賃不計；FCFF 以「折舊攤銷減租賃本金償還」為加回，租賃現金成本已扣；高案＝另加全額租賃負債（上界）", judg=True)
inp("lease_ir", "租賃利息 ÷ 租賃負債", "%", 0.04, "=33.81517*4/3/AVERAGE(817.091708,744.44151)", 0.061, "Derived", "三星 SDS 2026 年第 3 季連結檢閱報告書（2026-11-17）附註 13、14：前三季租賃負債利息 33.81517 十億韓元；租賃負債 2025 年底 817.091708、2026-09-30 744.44151 十億韓元 https://image.samsungsds.com/kr/investor/financial_info/report/__icsFiles/afieldfile/2026/11/17/(SDS)%2026년%203분기%20연결검토보고서.pdf", "FCFF 已扣租賃本金，利息另扣（預測期與終值）；租賃負債不列債務；附註未寫明期間，但金額大於單季利息費用合計 22.8、小於前三季合計 55.1，故為前三季；低＝韓國 10 年期公債殖利率水準，高＝以 9-30 餘額為分母")
inp("nci_cmp", "同業比較是否再扣非控制權益（0＝不扣；1＝v0.3 舊法，扣一次）", "旗標", None, 0, 1, "Derived", "docs/plan/歷史相對倍數_PS與PSG.md 第 5 節第 2 條：市值型 P/S × 合併營收已是母公司股東市值；舊法留作 Sens 對照")
inp("mi_0", "非控制權益（只扣一次）", "₩B", None, f"={H_('b_nci','N')}", None, "Verified", "StockAnalysis 季資產負債表（S&P Global；2026-09-30）", "G8：DCF 股權橋與 P/S 主腿各扣一次、不乘倍數")
inp("q3_ocf", "3Q26 營業活動現金流（評價日前已實現）", "₩B", None, G(FN.CF3Q["ocf"]), None, "Verified", "StockAnalysis 季現金流量表（S&P Global；Q3 2026）", "資料商第二來源；DART 未逐格核對")
inp("q3_cx", "3Q26 資本支出（有形＋無形）", "₩B", None, G(FN.CF3Q["cx_p"] + FN.CF3Q["cx_i"]), None, "Verified", "同上：有形 97.2＋無形 10.6；公司 IR 簡報 3Q26 CAPEX 107（互證）")
inp("q3_lease", "3Q26 債務償還（無有息借款，視為租賃本金）", "₩B", None, G(FN.CF3Q["lease"]), None, "Verified", "同上", "口徑同 Hist 年度「租賃負債本金償還」")
inp("q3_nonop", "3Q26 營業外損益（稅前）", "₩B", None, G(FN.Q3_26["nonop"]), None, "Interested-party", "ZDNet 引公司資料 10.3；公司 IR 簡報 10（互證）", "FCFF 為無槓桿口徑，已實現段扣除稅後營業外損益", inc=CS)
inp("q3_fcff", "3Q26 已實現 FCFF（模型口徑：營業現金流 − 資本支出 − 租賃本金 − 稅後營業外損益）", "₩B", None, "=q3_ocf-q3_cx-q3_lease-q3_nonop*(1-tax)", None, "Derived", "上列四項", "DCF 2H26E 欄＝模型 2H26E FCFF − 本值（評價日 2026-09-30 之前的現金流已在期末現金內，不重複計入）")
inp("q3_fcf", "3Q26 已實現自由現金流（公司口徑：營業現金流 − 資本支出 − 租賃本金）", "₩B", None, "=q3_ocf-q3_cx-q3_lease", None, "Derived", "上列三項", "CF 頁期末現金自 2026-09-30 起滾動時扣除")
inp("fx", "美元兌韓元（%s 收盤；用於把 Tokenomics 美元推論成本換成韓元）" % PXS, "韓元", 1300, FXC["rate"], 1600, "Verified", "software_ai/data/px/%s 代號 FX_USDKRW（Yahoo Finance）；v0.1 為 1,450（Assumed，當時未找到收盤匯率）" % PXF, "推論成本占比極小；低高區間 1,300～1,600 沿用（Assumed）")
sec("B. 營收：AI 前基準（SI＋ITO 人力計價、雲端基線、物流轉手）與 AI 資料中心")
inp("h2_pers", "4Q26E 年增相對 3Q26 年增的延續比例（各產品線）", "比例", 0.4, 0.75, 1.0, "Assumed", "判斷；3Q26 年增 SI＋ITO −3.9%、Cloud +18.0%、Logistics +16.5%（Hist Derived）", "Recon 顯示 4Q26E 與公司口頭說法的差距，不用說法反推", judg=True)
inp("pg", "每小時單價年增（工資與組合；AI 前；SI＋ITO）", "%", 0.0, 0.015, 0.03, "Assumed", "判斷；公司未揭露單價趨勢")
inp("gv_27", "SI＋ITO 需求量年增 FY2027（AI 前）", "%", -0.06, -0.035, -0.01, "Assumed", "判斷；SI＋ITO 營收 FY2023–FY2025 年增 −12.1%／−3.5%／−5.3%、9M26 −3.3%（Hist Derived；部分轉入 Cloud 的分類移動不可分）", "名目年增 ≈ (1＋需求量)×(1＋單價) − 1", judg=True)
inp("gv_32", "SI＋ITO 需求量年增 FY2032（線性收斂）", "%", -0.02, -0.005, 0.01, "Assumed", "判斷")
inp("gc_27", "Cloud 基線年增 FY2027（不含 AI 資料中心增量）", "%", 0.09, 0.137, 0.18, "Assumed", "2026 前三季實績年增延伸到 2027 年；Cloud 年增 FY2023–FY2025 +61.7%（FY2023 起 +61.7%）／+23.5%／+15.4%，9M26 +13.7%；公司 1Q26 口頭 2026 中個位數（Interested-party，與實績不符，不採）", "", judg=True)
inp("gc_32", "Cloud 基線年增 FY2032", "%", 0.03, 0.05, 0.08, "Assumed", "判斷")
inp("gl_27", "Logistics 營收年增 FY2027（轉手性質；貨量×運價）", "%", -0.03, 0.02, 0.07, "Assumed", "判斷；FY2023–FY2025 −36.4%（運價高峰回落）／+3.6%／−0.5%，9M26 +4.9%；公司口頭 FY2027 持平或小幅增加（Interested-party）")
inp("gl_32", "Logistics 營收年增 FY2032", "%", 0.0, 0.025, 0.04, "Assumed", "判斷")
inp("mw_29", "AI 基礎設施容量 2029（MW）", "MW", None, f"={H_('o_mw29','I')}", None, "Interested-party", "公司（媒體轉述）：現 110 → 2029 年 230", "容量路徑為公司目標；實現率另設（dcreal）", inc=CS)
inp("mw_31", "AI 基礎設施容量 2031（MW；含 DBO）", "MW", None, f"={H_('o_mw31','I')}", None, "Interested-party", "公司（媒體轉述）：2031 年 800 MW 以上（其中 DBO 約 500）", "2032 持平於 2031", inc=CS)
inp("mw_0", "AI 基礎設施容量：現況（2026-07）", "MW", None, f"={H_('o_mw0','I')}", None, "Interested-party", "同上；現有容量視為已在 FY2026E 營收內", inc=CS)
inp("rev_mw", "每 MW 年營收（₩B；DBO 公司目標 1 兆 ÷ 500 MW ＝ 2.0 之類比）", "₩B/MW", 1.2, 2.0, 3.0, "Analogy", "Derived 自公司 DBO 年營收目標（以上）與容量目標（Interested-party）；DBO 設計建造營運費與雲端出租計價不同，故為類比", "分不出來：DBO 的收費結構與客戶是否出資未揭露", judg=True)
inp("mg_dc", "AI 資料中心增量營業利益率（已扣折舊）", "%", 0.06, 0.12, 0.20, "Assumed", "判斷；公司未揭露 DBO 或 AI 運算出租利潤率", "承重輸入", judg=True)
inp("cx_mw", "每 MW 建置資本支出（₩B；公司 AI 基礎設施 5 兆 ÷ 增量約 690 MW 之類比）", "₩B/MW", 4.0, 7.0, 12.0, "Analogy", "Derived 自公司 AI 基礎設施投資額（含資本支出、股權投資、DBO；Interested-party）與容量目標", "口徑含股權投資與 DBO，不等於自有資本支出", judg=True)
inp("own_sh", "自有出資占比（DBO 由客戶出資的部分不計）", "比例", 0.1, 0.3, 0.6, "Assumed", "判斷；公司未揭露出資結構", "承重輸入：決定增量營收的資本支出與 FCFF", judg=True)
inp("dc_life", "AI 資料中心資產折舊年限", "年", 10, 15, 20, "Assumed", "判斷")
inp("dcreal_A", "情境 A：AI 資料中心容量路徑實現率（相對公司目標增量）", "比例", None, 1.0, None, "Assumed", "判斷；公司目標為 Interested-party", "")
inp("dcreal_B", "情境 B：AI 資料中心容量路徑實現率", "比例", None, 0.5, None, "Assumed", "判斷")
inp("dcreal_C", "情境 C：AI 資料中心容量路徑實現率", "比例", None, 0.2, None, "Assumed", "判斷")
sec("C. 命題：SI＋ITO 交付人員恆等式與 AI（原型 L；變數同 unit_economics）")
inp("util", "利用率（計費工時 ÷ 工時）", "比例", 0.72, 0.80, 0.85, "Assumed", "公司未揭露利用率（未找到）；類比 IT 服務慣例", "只影響隱含人數與節省人力的換算", judg=True)
inp("hrs_y", "每人年工時", "小時", 1800, 1900, 2000, "Assumed", "判斷")
inp("rate0", "FY2026E 每計費小時單價（AI 前；韓元）", "韓元", 50000, 70000, 95000, "Analogy", "類比韓國 SW 事業對價基準；Samsung SDS 未揭露。由恆等式推隱含人數；員工數與外包人數未找到，無法對照", "G2-1：未揭露 token 量或代理任務量，無法以揭露校準每任務 token", judg=True)
inp("c_head", "每名交付人員年成本（員工＋外包，₩M）", "₩M", 70, 90, 120, "Assumed", "判斷；人事費與外包費拆分未取得（未找到）")
inp("sav_r", "自動化省下人力的成本實現率", "比例", 0.5, 0.7, 0.9, "Assumed", "判斷")
inp("proj_m", "AI 新專案營業利益率", "%", 0.10, 0.15, 0.25, "Assumed", "判斷；IT Services 分部營業利益率約 12%（2Q26–3Q26，媒體轉述公司資料）")
inp("auto_A", "情境 A：AI 增量自動化比例（FY2032 相對 FY2026E，計費工時被取代的比例）", "比例", None, 0.30, None, "Assumed", "判斷；公司揭露 FabriX 集團用戶約 9 萬、Brity Works 公部門累計 33 萬（口頭，Interested-party），無任務量")
inp("auto_B", "情境 B：AI 增量自動化比例", "比例", None, 0.25, None, "Assumed", "同上")
inp("auto_C", "情境 C：AI 增量自動化比例", "比例", None, 0.25, None, "Assumed", "同上")
inp("ret_A", "情境 A：價格保留率（客戶不分享生產力的比例）", "比例", None, 0.85, None, "Assumed", "判斷；關係人營收占 81.6%（媒體轉引 DART，第二來源），客戶議價力強，A 假設仍保留高")
inp("ret_B", "情境 B：價格保留率", "比例", None, 0.65, None, "Assumed", "判斷；集團關係人客戶預期分享較多")
inp("ret_C", "情境 C：價格保留率（客戶要求分享，改採結果計價）", "比例", None, 0.45, None, "Assumed", "判斷")
inp("proj_A", "情境 A：AI 新專案營收占 AI 前基準的比例（FY2032）", "比例", None, 0.05, None, "Assumed", "判斷")
inp("proj_B", "情境 B：AI 新專案營收比例", "比例", None, 0.03, None, "Assumed", "判斷")
inp("proj_C", "情境 C：AI 新專案營收比例", "比例", None, 0.015, None, "Assumed", "判斷")
inp("inf_mult", "代理額外推論倍數（重試、工具呼叫、審查）", "倍", 1, 5, 50, "Assumed", "判斷；Tokenomics 為單次任務嘗試的 token", "G2-1：未揭露，標 Assumed")
inp("tk_tier", "模型層級（1＝Terra、2＝Sol、3＝Astra；選哪層價格屬 Analogy）", "層級", 1, 2, 3, "Analogy", "Tokenomics v22.6 IF_Price*／IF_TaskSucc*（Thesis 頁）；市場價，非全成本", "G2-1、2：價格層級為類比")
sec("D. 分部利潤（最近兩季實績起點，全期持平；原則第 10 節第 35 條、G2-3）")
inp("mg_it", "IT Services 營業利益率（2Q26＋3Q26 合計；含雲端；媒體轉述公司資料）", "%", 0.105, f"=({H_('oi_it','M')}+{H_('oi_it','N')})/({H_('it','M')}+{H_('it','N')})", f"={H_('oi_it','G')}/{H_('it','G')}", "Derived", "Hist 第 C 節；低＝假設、高＝FY2025A（827.1 ÷ 6,543.5）", "低高＝Assumed；分部營業利益只有物流為公司揭露")
inp("mg_lg", "Logistics 營業利益率（2Q26＋3Q26 合計）", "%", 0.012, f"=({H_('oi_log','M')}+{H_('oi_log','N')})/({H_('log','M')}+{H_('log','N')})", f"={H_('oi_log','G')}/{H_('log','G')}", "Derived", "Hist 第 C 節；高＝FY2025A（130.0 ÷ 7,386.4）", "低高＝Assumed")
inp("sga_r", "營業費用率（FY2025 實績 (毛利−營業利益)÷營收；只用於標準損益表拆分，不影響營業利益）", "%", None, f"=({H_('gp','G')}-{H_('oi','G')})/{H_('rev','G')}", None, "Derived", "Hist FY2025", "G2-3：基準持平")
sec("E. 損益以下、現金流與股東回饋")
inp("fin_net", "財務收益淨額（年；FY2025 實績）", "₩B", 60, f"={H_('pbt','G')}-{H_('oi','G')}", 190, "Derived", "Hist：FY2023 177.3、FY2024 191.7、FY2025 118.7；3Q26 營業外損益 10.3（匯兌損失）", "低高＝Assumed；預測期不隨淨現金增加而增加")
inp("tax", "稅率（FY2025 實績 稅 ÷ 稅前）", "%", 0.24, f"={H_('tax','G')}/{H_('pbt','G')}", 0.29, "Derived", "Hist FY2025；FY2024 28.4%、FY2023 28.8%", "低高＝Assumed")
inp("mi_r", "非控制權益占當期利益比（FY2025）", "%", None, f"=1-{H_('ni','G')}/{H_('nit','G')}", None, "Derived", "Hist FY2025")
inp("payout", "配息率（占歸屬母公司淨利；FY2025 實績；公司三年 30% 政策）", "%", 0.30, f"=3190*{H_('b_sh_out','I')}/{H_('ni','G')}/1000", 0.45, "Derived", "FY2025 DPS 3,190 × 股數 ÷ 歸屬淨利（新聞稿）；低高＝Assumed", "公司政策為 Interested-party；實績 32.5%", judg=True)
inp("capex_r", "資本支出（現金，有形＋無形，不含 AI 資料中心增量）÷ 營收（FY2023–FY2025 平均）", "%", 0.025, f"=AVERAGE(({H_('cx_p','E')}+{H_('cx_i','E')})/{H_('rev','E')},({H_('cx_p','F')}+{H_('cx_i','F')})/{H_('rev','F')},({H_('cx_p','G')}+{H_('cx_i','G')})/{H_('rev','G')})", 0.045, "Derived", "Hist 年度現金流；FY2025 單年 2.6% 偏低，取三年平均", "低高＝Assumed")
inp("da_r", "折舊攤銷（扣租賃本金償還後；FY2025）÷ 營收（不含 AI 資料中心增量折舊）", "%", 0.024, f"=({H_('da','G')}-{H_('lease','G')})/{H_('rev','G')}", 0.033, "Derived", "Hist FY2025：折舊攤銷含使用權資產 630.0 減租賃本金償還 242.2；2026 年前三季使用權資產折舊實為 203.453（三星 SDS 2026 年第 3 季連結檢閱報告書（2026-11-17）附註 13），FY2025 全年未另查", "代理：租賃本金償還≈使用權資產折舊；與淨債務不另計租賃一致；低高＝Assumed")
inp("wc_k", "營運資金增加 ÷ 營收增量", "比例", 0.0, 0.10, 0.30, "Assumed", "Hist：OCF 減（淨利＋折舊）FY2023 +147、FY2024 −158、FY2025 −209，正負不定、無法回歸（現金流量表營運項目細節未取得）", "規格要求歷史比率；此為代理", judg=True)
sec("F. 折現率與目標價規則")
inp("rf", "無風險利率（韓國 10 年期國債，%s）" % RFD.isoformat(), "%", RFC["value"] - 0.01, RFC["value"], RFC["value"] + 0.01, RFC["tag"], "software_ai/data/%s px.rf(\"KR\")：Trading Economics 南韓 10 年期公債頁（3.9350，敘述句 3.94%%）" % MPF, "低高＝±1pt（Assumed）；單一來源；v0.1 為 3.78%（2026-11-26）", inc="資料商頁面：非官方收盤；單一來源")
inp("beta_raw", "Samsung SDS 原始 β（5 年，資料商）", "倍", None, P["beta_raw"], None, "Verified", "StockAnalysis 統計頁（2026-09-18）", "單一資料商；自算產業 β 文件無韓國 IT 服務組；第二來源未找到")
inp("beta", "β（Blume：0.67×原始＋0.33）", "倍", "=0.67*beta_raw+0.33-0.3", "=0.67*beta_raw+0.33", "=0.67*beta_raw+0.33+0.3", "Derived", "docs/plan/自算產業β_20261105.md 的 Blume 規則；低高＝±0.3（Analogy）")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "個股 DCF 標準規格第 2 節預設")
inp("kd", "稅前負債成本（可轉債票息 2.5%；有效利率含轉換權價值，未取得）", "%", 0.025, f"={H_('o_cb_cpn','I')}", 0.045, "Derived", "媒體引公司公告；低高＝Assumed", "價內時債務權重為 0，影響只在不轉換案")
inp("g_tv", "永續成長率上限（實際取 MIN(本值, 10 年期公債殖利率)）", "%", 0.02, 0.03, 0.04, "Assumed", "個股 DCF 標準規格第 3 節")
inp("ronic_sp", "RONIC − WACC", "pt", 0.0, 0.0, 0.05, "Assumed", "規格預設 RONIC＝WACC")
inp("wacc_adj", "WACC 調整", "pt", None, 0.0, None, "Assumed", "無")
inp("w_dcf", "目標價中 DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節預設各半")
inp("tp_wA", "情境權重 A", "比例", None, 0.25, None, "Assumed", "預設 25／50／25（X4）", judg=True)
inp("tp_wB", "情境權重 B", "比例", None, 0.50, None, "Assumed", "同上", judg=True)
inp("tp_wC", "情境權重 C", "比例", None, 0.25, None, "Assumed", "同上", judg=True)
inp("ps_med", "同業中位 P/S（8 家；%s，市值÷最新 TTM 營收）" % PPF, "倍", None, "=MEDIAN(Val!$C$1:$C$2)", None, "Derived", "software_ai/data/relmult_hist/out/%s（價格＝%s；股數與 TTM 營收見 data/px/peer_fundamentals_%s.csv；Derived）；中位數與該檔 peer_median_ps 核對一致；非價格日者逐家標價格日（> 2 個交易日者標逾期）" % (PPF, _PSQ, PX.DATE), "Comparable 主腿（G6）：P/S 口徑與 PS／PSG 相對值同口徑")
inp("ps_q", "同業 P/S 目標價格日", "日期", None, datetime.date.fromisoformat(_PSQ), None, "Verified", PPF + " as_of", "非此日者逐家標逾期（Val 與 README）")
inp("ps_db", "同業 P/S 資料庫最近一季中位（2026-06-30）", "倍", None, PS_DB, None, "Derived", "samsungsds.json／" + PPF + " db_last_quarter", "只作對照，不進模型")
inp("rm_adj", "相對倍數調整係數（歷史相對倍數基準；承重輸入；只用 PS 讀數）", "倍", _G["sens"]["low"], _G["geo_base"], _G["sens"]["high"], "Derived", "software_ai/data/relmult_hist/out/samsungsds.json 的 geo_base（" + _G["base_source"] + "）；低高＝sens.low／sens.high", "PSG 有效點 " + str(_RM["valid_points"]["psg"]) + " < 12，讀數 " + f"{_G['psg_reading_ref_only']:.4f}" + " 只作參考；PS 有效點 " + str(_RM["valid_points"]["ps"]) + "；Sens 缺 psg_only 一案", judg=True)
IN_ROW = {}; r = 4
for row in ROWS:
    if row[0] == "sec": IN.cell(r, 1, row[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, src, note, judg, inc = row
    if key in OVR: base = OVR[key]
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for j, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            c = IN.cell(r, j, v)
            if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
            c.number_format = "yyyy-mm-dd" if unit == "日期" else ("0.0%" if unit in ("%", "pt") else "#,##0.000")
    IN.cell(r, 7, tag); IN.cell(r, 8, src); IN.cell(r, 9, note)
    if tag == "Interested-party": IN.cell(r, 10, inc or CS)
    if judg:
        for cc in range(1, 10): IN.cell(r, cc).fill = KEY
    dn(key, f"In!$E${r}"); IN_ROW[key] = r; r += 1
for col, w in zip("ABCDEFGHIJ", [14, 70, 10, 10, 11, 10, 16, 80, 70, 50]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"
# ===================================== Q（四季）
Q["A1"] = "Q — 最近四季（₩B）。4Q25 為 FY2025 減前三季（分部）或公司新聞稿；3Q26 歸屬母公司淨利 176.5（資料商；公司 IR 簡報 177）；季淨利含非控制權益者取資料商（AlphaSquare）。"
Q["A2"] = "核對：4 季合計＝TTM（營收：FY2025＋1H26＋3Q26−1H25−3Q25；3Q25 為 Derived，故為算術核對）。"
hdr(Q, 3, ["項目", "單位", "4Q25", "1Q26", "2Q26", "3Q26", "標記", "來源", "來源誘因"])
QR = {}
for i, (nm, k, v, tg) in enumerate([("營收", "rev", [G(x) for x in QT["rev"]], "Verified"), ("營業利益（1Q26 含退休給付準備金一次性 112.0）", "oi", [G(x) for x in QT["oi"]], "Verified"),
                                    ("IT Services 營收", "it", [G(x) for x in QT["it"]], "Verified"), ("其中 Cloud 營收", "cloud", [G(x) for x in QT["cloud"]], "Verified"), ("Logistics 營收", "log", [G(x) for x in QT["log"]], "Verified"),
                                    ("當期淨利（含非控制權益）", "nit", [G(x) for x in QT["nit"]], "Verified"), ("歸屬母公司淨利", "ni", [G(x) for x in QT["ni"]], "Verified")]):
    rr = 4 + i; QR[k] = rr; Q.cell(rr, 1, nm); Q.cell(rr, 2, "₩B")
    for j, x in enumerate(v):
        c = Q.cell(rr, 3 + j, x if x is not None else "未找到"); c.font = BLUE; c.number_format = "#,##0.000"
    Q.cell(rr, 7, tg); Q.cell(rr, 8, "公司新聞稿（4Q25 分部為 Derived）；淨利為資料商；見 facts_samsungsds.csv")
rr = 12; Q.cell(rr, 1, "核對：四季營收合計 − (FY2025 + 1H26 + 3Q26 − 1H25 − 3Q25)")
Q.cell(rr, 3, f"=SUM(C4:F4)-({H_('rev','G')}+{H_('rev','I')}+{H_('rev','N')}-{H_('rev','H')}-{H_('rev','J')})").number_format = "0.000"; QR["chk"] = rr
Q.column_dimensions["A"].width = 60; Q.column_dimensions["H"].width = 70
# ===================================== Thesis（命題：L 原型單位經濟引擎＋雲端用量）
widths(TH)
TH["A1"] = ("Thesis — 命題：AI 進入 IT 服務後，SI＋ITO 每名交付人員年的營收變化＝AI 新專案增量 − 價格侵蝕（客戶分享生產力）− 推論成本；利潤再加自動化省下的人力成本。恆等式：營收（不含 AI 新專案）＝人數 × 利用率 × 每人年工時 × 實現小時單價。"
            "雲端另列用量驅動：AI 資料中心容量增量 × 每 MW 年營收 × 實現率。變數名稱同 unit_economics（v0.2 改讀）；推論成本只讀 Tokenomics v22.6 快照（市場價，不用全成本）。")
TH["A2"] = "範圍：恆等式驅動 SI＋ITO（IT Services 不含 Cloud）；Cloud 基線以成長路徑，AI 資料中心增量以容量驅動；Logistics 為貨量×運價的轉手營收，不套原型 L、無 AI 效果。AI 效果以 FY2026E 為零點、FY2032 到位、線性。三星關係人營收占 81.6%（媒體轉引 DART，第二來源），不另設假設。"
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
T_ = lambda k: f"$C${TKR[k]}"
TH.cell(r, 1, "每次嘗試推論成本（美元；選定層級）"); TH.cell(r, 2, "$"); TH.cell(r, 3, f"=({T_('tf')}*CHOOSE(tk_tier,{T_('pf1')},{T_('pf2')},{T_('pf3')})+{T_('tc')}*CHOOSE(tk_tier,{T_('pc1')},{T_('pc2')},{T_('pc3')})+{T_('td')}*CHOOSE(tk_tier,{T_('po1')},{T_('po2')},{T_('po3')}))/1000000").number_format = "0.00000"; TKR["att"] = r; r += 1
TH.cell(r, 1, "每個成功任務推論成本（韓元；÷成功率 × 代理額外倍數 × 匯率）"); TH.cell(r, 2, "韓元"); TH.cell(r, 3, f"=C{TKR['att']}/CHOOSE(tk_tier,{T_('s1')},{T_('s2')},{T_('s3')})*inf_mult*fx").number_format = "#,##0.00"; TKR["task"] = r; r += 2
head(TH, r, "4Q26E 推估（公司揭露 3Q26 與 4Q25；3Q25 為 Derived）"); r += 1
Q4 = {}
for k, nm in (("siito", "SI＋ITO"), ("cloud", "Cloud"), ("log", "Logistics")):
    Q4[k] = r; TH.cell(r, 1, f"4Q26E：{nm}（＝4Q25 ×(1＋延續比例 × 3Q26 年增)）"); TH.cell(r, 2, "₩B")
    TH.cell(r, 3, f"={H_(k,'K')}*(1+h2_pers*({H_(k,'N')}/{H_(k,'J')}-1))").number_format = "#,##0.000"
    TH.cell(r, NOTE_C, "公司口頭：4Q26 IT Services 較 3Q26 增加 200 十億以上（Interested-party），不用於反推" if k == "siito" else None); r += 1
r += 1
head(TH, r, "AI 前基準營收（三情境共用；₩B）"); r += 1
TR = {}
TR["t"] = r; put(TH, r, "t（FY2026E＝0）", "年", {"26": 0, 27: 1, 28: 2, 29: 3, 30: 4, 31: 5, 32: 6}, "0"); r += 1
def lin(a, b, c): return f"={a}+({b}-{a})*({c}{TR['t']}-1)/5"
TR["gv"] = r; put(TH, r, "SI＋ITO 需求量年增（AI 前；FY2027→FY2032 線性）", "%", {c: lin("gv_27", "gv_32", c) for c in FCOL}, "0.0%"); r += 1
TR["gc"] = r; put(TH, r, "Cloud 基線年增", "%", {c: lin("gc_27", "gc_32", c) for c in FCOL}, "0.0%"); r += 1
TR["gl"] = r; put(TH, r, "Logistics 年增", "%", {c: lin("gl_27", "gl_32", c) for c in FCOL}, "0.0%"); r += 1
for k, nm, gk in (("siito", "SI＋ITO（AI 前）", None), ("cloud", "Cloud 基線（不含 AI 資料中心增量）", "gc"), ("log", "Logistics", "gl")):
    TR["S" + k] = r; vals = {}
    hh = {"23": "E", "24": "F", "25": "G"}
    for p, hc in hh.items(): vals[p] = f"={H_(k, hc)}"
    vals["1H"] = f"={H_(k,'I')}"; vals["2H"] = f"={H_(k,'N')}+$C${Q4[k]}"; vals["26"] = f"=F{r}+G{r}"
    for i, c in enumerate(FCOL):
        pc = "H" if i == 0 else FCOL[i - 1]
        vals[c] = f"={pc}{r}*(1+{c}{TR['gv']})*(1+pg)" if k == "siito" else f"={pc}{r}*(1+{c}{TR[gk]})"
    put(TH, r, f"AI 前外部營收：{nm}", "₩B", vals, "#,##0.000", "2H26E＝3Q26A＋4Q26E" if k == "siito" else None); r += 1
TR["pool"] = r; put(TH, r, "人力計價池（SI＋ITO；AI 前）", "₩B", {c: f"={c}{TR['Ssiito']}" for c in ["H"] + list(FCOL)}, "#,##0.000", bold=True); r += 1
TR["P"] = r; put(TH, r, "單價指數（AI 前）", "倍", {"26": 1, **{c: f"=(1+pg)^{c}{TR['t']}" for c in FCOL}}, "0.0000"); r += 1
TR["pp"] = r; put(TH, r, "AI 前實現小時單價", "韓元", {c: f"=rate0*{c}{TR['P']}" for c in ["H"] + list(FCOL)}, "#,##0"); r += 1
TR["hp"] = r; put(TH, r, "AI 前需求工時", "百萬小時", {c: f"={c}{TR['pool']}*1000/{c}{TR['pp']}" for c in ["H"] + list(FCOL)}, "#,##0.00"); r += 1
TR["Np"] = r; put(TH, r, "AI 前所需交付人員（隱含）", "人", {c: f"={c}{TR['hp']}*1000000/(util*hrs_y)" for c in ["H"] + list(FCOL)}, "#,##0"); r += 1
TR["mw"] = r; put(TH, r, "AI 基礎設施容量路徑（公司目標；2029、2031 兩點間線性內插，Interested-party／Assumed）", "MW", {"26": "=mw_0", 27: "=mw_0+(mw_29-mw_0)/3", 28: "=mw_0+(mw_29-mw_0)*2/3", 29: "=mw_29", 30: "=(mw_29+mw_31)/2", 31: "=mw_31", 32: "=mw_31"}, "#,##0"); r += 2
SC = {}
for X_ in "ABC":
    head(TH, r, f"情境 {X_}：AI 單位經濟引擎（SI＋ITO；雲端用量）"); r += 1; E = {}
    def rw(k, label, unit, f, fmt="#,##0.000", note=None):
        global r
        E[k] = r; put(TH, r, label, unit, {c: f(c) for c in ["H"] + list(FCOL)}, fmt, note); r += 1
    pool, tt = TR["pool"], TR["t"]
    rw("auto", "AI 增量自動化比例", "比例", lambda c: f"=auto_{X_}*{c}{tt}/6", "0.0%")
    rw("prj", "AI 新專案營收（增量）", "₩B", lambda c: f"=proj_{X_}*{c}{tt}/6*{c}{pool}")
    rw("ero", "價格侵蝕（客戶分享生產力＝AI 前營收 × 自動化 ×（1 − 價格保留率））", "₩B", lambda c: f"={c}{pool}*{c}{E['auto']}*(1-ret_{X_})")
    rw("rev", "SI＋ITO 營收（含 AI 新專案）", "₩B", lambda c: f"={c}{pool}-{c}{E['ero']}+{c}{E['prj']}", note="＝AI 前營收 − 侵蝕 ＋ AI 新專案")
    rw("f", "營收因子（÷ AI 前）", "倍", lambda c: f"={c}{E['rev']}/{c}{pool}", "0.0000")
    rw("bh", "計費工時（AI 後；不含 AI 新專案）", "百萬小時", lambda c: f"={c}{TR['hp']}*(1-{c}{E['auto']})", "#,##0.00")
    rw("pe", "實現每計費小時單價（AI 後）", "韓元", lambda c: f"=({c}{pool}-{c}{E['ero']})*1000/{c}{E['bh']}", "#,##0")
    rw("N", "所需交付人員（AI 後）", "人", lambda c: f"={c}{E['bh']}*1000000/(util*hrs_y)", "#,##0")
    rw("id", "恆等式核對：營收 − 人數 × 利用率 × 工時 × 單價 − AI 新專案（應為 0）", "₩B", lambda c: f"={c}{E['rev']}-{c}{E['prj']}-{c}{E['N']}*util*hrs_y*{c}{E['pe']}/1000000000", "0.000000")
    rw("sav", "省下人力成本（省下人數 × 每人年成本 × 單價指數 × 實現率）", "₩B", lambda c: f"=({c}{TR['Np']}-{c}{E['N']})*c_head*{c}{TR['P']}*sav_r/1000")
    rw("inf", "推論成本（取代工時 ÷ 任務長度 × 每任務成本）", "₩B", lambda c: f"={c}{TR['hp']}*{c}{E['auto']}/{T_('len')}*$C${TKR['task']}/1000", "#,##0.0000", "G2-1：未揭露任務量，任務數由取代工時推得（Derived）；每任務成本 Assumed 倍數")
    rw("dmw", "AI 資料中心容量增量（相對現況，實現後）", "MW", lambda c: f"=dcreal_{X_}*({c}{TR['mw']}-mw_0)", "#,##0.0")
    rw("dcr", "AI 資料中心營收增量（Cloud 用量驅動）", "₩B", lambda c: f"={c}{E['dmw']}*rev_mw")
    rw("dco", "AI 資料中心營業利益（已扣折舊）", "₩B", lambda c: f"={c}{E['dcr']}*mg_dc")
    rw("dcx", "AI 資料中心自有資本支出", "₩B", lambda c: (f"=own_sh*cx_mw*({c}{E['dmw']}-{'0' if c=='H' else ('H' if c=='I' else chr(ord(c)-1)) + str(E['dmw'])})"))
    rw("dda", "AI 資料中心折舊（累計自有資本支出 ÷ 年限；FCFF 加回）", "₩B", lambda c: f"=SUM($H{E['dcx']}:{c}{E['dcx']})/dc_life")
    rw("net", "AI 淨效果（營收口徑）＝AI 新專案增量 ＋ AI 資料中心營收增量 − 價格侵蝕 − 推論成本", "₩B", lambda c: f"={c}{E['prj']}+{c}{E['dcr']}-{c}{E['ero']}-{c}{E['inf']}")
    rw("aiop", "AI 營業利益效果（SI＋ITO）＝−侵蝕 ＋ AI 新專案 × 利益率 ＋ 省下人力 − 推論成本", "₩B", lambda c: f"=-{c}{E['ero']}+{c}{E['prj']}*proj_m+{c}{E['sav']}-{c}{E['inf']}", note="進 PL IT Services 營業利益；AI 資料中心營業利益另列")
    rw("be", "損益兩平所需價格保留率（SI＋ITO 營業利益效果＝0；公式反解）", "比例", lambda c: f'=IF({c}{E["auto"]}>0,1-({c}{E["prj"]}*proj_m+{c}{E["sav"]}-{c}{E["inf"]})/({c}{pool}*{c}{E["auto"]}),"—")', "0.0%")
    rw("ph", "每交付人員：營收（不含 AI 新專案）", "₩M／人", lambda c: f"=({c}{pool}-{c}{E['ero']})*1000/{c}{E['N']}", "#,##0.00")
    rw("pnet", "每交付人員：AI 淨效果（SI＋ITO 營收口徑）", "₩M／人", lambda c: f"=({c}{E['prj']}-{c}{E['ero']}-{c}{E['inf']})*1000/{c}{E['N']}", "#,##0.000")
    rw("pinf", "每交付人員：推論成本", "₩M／人", lambda c: f"={c}{E['inf']}*1000/{c}{E['N']}", "#,##0.0000")
    SC[X_] = E; r += 1
TH.column_dimensions["A"].width = 70
# ===================================== PL
widths(PL)
PL["A1"] = "PL — 分部營收（外部客戶）→ 分部營業利益 → 合併損益（₩B；三情境）。分部＝公司官方報告分部（IT Services、Logistics；Cloud 為 IT Services 內公司固定揭露的次產品線）。FY2026E＝1H26A＋2H26E（3Q26A＋4Q26E）；2H26E 營業利益＝3Q26A＋4Q26E。"
PL["A2"] = "歷史期營收合計核對對 Hist 公司揭露合併營收（差額為分部新聞稿取到 0.1 十億的四捨五入，≤ 0.05）；分部營業利益只有物流為公司揭露（IT Services＝合併減物流，Derived）。GAAP 口徑（K-IFRS）。"
PR = {}; r = 4
hmap = {"23": "E", "24": "F", "25": "G", "1H": "I"}
for X_ in "ABC":
    pre = "" if X_ == "B" else f"情境 {X_}｜"
    head(PL, r, f"情境 {X_}" + ("（基準）" if X_ == "B" else "")); hrow_ = r; r += 1; Rr = {"hdr": hrow_}; E = SC[X_]
    # 子列與分部
    Rr["it"] = r; Rr["si"] = r + 1; Rr["cl"] = r + 2; Rr["lg"] = r + 3
    ra, rs, rcl, rl = Rr["it"], Rr["si"], Rr["cl"], Rr["lg"]
    v_it = {p: f"={COL[p]}{rs}+{COL[p]}{rcl}" for p in YK}
    put(PL, ra, pre + "IT Services", "₩B", {p: (f"={H_('it',hmap[p])}" if p in hmap else v_it[p]) for p in YK}, "#,##0.000", "外部客戶營收；＝SI＋ITO ＋ Cloud；歷史取公司新聞稿")
    sv = {p: f"={H_('siito',hmap[p])}" for p in hmap}; sv["2H"] = f"=Thesis!G{TR['Ssiito']}"; sv["26"] = f"=F{rs}+G{rs}"
    for c in FCOL: sv[c] = f"=Thesis!{c}{E['rev']}"
    put(PL, rs, pre + "SI＋ITO", "₩B", sv, "#,##0.000", "子產品線＝IT Services 減 Cloud；預測期＝Thesis 命題引擎營收（含 AI 新專案、扣價格侵蝕）")
    cv = {p: f"={H_('cloud',hmap[p])}" for p in hmap}; cv["2H"] = f"=Thesis!G{TR['Scloud']}"; cv["26"] = f"=F{rcl}+G{rcl}"
    for c in FCOL: cv[c] = f"=Thesis!{c}{TR['Scloud']}+Thesis!{c}{E['dcr']}"
    put(PL, rcl, pre + "Cloud（Samsung Cloud Platform＋MSP）", "₩B", cv, "#,##0.000", "公司固定揭露的次產品線；預測期＝Cloud 基線＋AI 資料中心增量（用量驅動）")
    lv = {p: f"={H_('log',hmap[p])}" for p in hmap}; lv["2H"] = f"=Thesis!G{TR['Slog']}"; lv["26"] = f"=F{rl}+G{rl}"
    for c in FCOL: lv[c] = f"=Thesis!{c}{TR['Slog']}"
    put(PL, rl, pre + "Logistics", "₩B", lv, "#,##0.000", "外部客戶營收；貨代轉手性質，低毛利")
    r += 4
    Rr["rev"] = r; put(PL, r, pre + "合併營收", "₩B", {**{p: f"=Hist!{hmap[p]}{HR['rev']}".replace("Hist!", "Hist!") for p in hmap}, **{p: f"={COL[p]}{ra}+{COL[p]}{rl}" for p in ["2H", "26"] + list(YK[6:])}}, "#,##0.000", bold=True)
    for p in hmap: PL[f"{COL[p]}{r}"] = f"=Hist!{hmap[p]}{HR['rev']}"
    r += 1
    Rr["chk"] = r; put(PL, r, f"檢查：分部合計 − 合併營收（情境 {X_}）", "₩B", {p: f"={COL[p]}{ra}+{COL[p]}{rl}-{COL[p]}{Rr['rev']}" for p in YK}, "0.000"); r += 1
    Rr["chk2"] = r; put(PL, r, f"檢查：產品線合計 − 分部（情境 {X_}）", "₩B", {p: f"={COL[p]}{rs}+{COL[p]}{rcl}-{COL[p]}{ra}" for p in YK}, "0.000", "SI＋ITO ＋ Cloud 對 IT Services"); r += 1
    Rr["yoy"] = r; put(PL, r, pre + "營收年增率", "%", {p: f"={COL[p]}{Rr['rev']}/{COL[q_]}{Rr['rev']}-1" for p, q_ in [("24", "23"), ("25", "24"), (26, "25"), (27, 26), (28, 27), (29, 28), (30, 29), (31, 30), (32, 31)] if True and False} | {"24": f"=D{Rr['rev']}/C{Rr['rev']}-1", "25": f"=E{Rr['rev']}/D{Rr['rev']}-1", "26": f"=H{Rr['rev']}/E{Rr['rev']}-1", 27: f"=I{Rr['rev']}/H{Rr['rev']}-1", 28: f"=J{Rr['rev']}/I{Rr['rev']}-1", 29: f"=K{Rr['rev']}/J{Rr['rev']}-1", 30: f"=L{Rr['rev']}/K{Rr['rev']}-1", 31: f"=M{Rr['rev']}/L{Rr['rev']}-1", 32: f"=N{Rr['rev']}/M{Rr['rev']}-1"}, "0.0%"); r += 1
    oi_r = {}
    oi_r["it"] = r; ov = {"24": f"=Hist!F{HR['oi_it']}", "25": f"=Hist!G{HR['oi_it']}"}
    ov["2H"] = f"=Hist!N{HR['oi_it']}+mg_it*(Thesis!$C${Q4['siito']}+Thesis!$C${Q4['cloud']})"
    for c in FCOL: ov[c] = f"=mg_it*(Thesis!{c}{TR['Ssiito']}+Thesis!{c}{TR['Scloud']})+Thesis!{c}{E['aiop']}+Thesis!{c}{E['dco']}"
    put(PL, r, pre + "營業利益：IT Services", "₩B", ov, "#,##0.000", "歷史＝合併減物流（Derived）；預測＝利益率 ×（AI 前 SI＋ITO ＋ Cloud 基線）＋ AI 效果 ＋ AI 資料中心營業利益；FY2026E 分部拆分（1H）未找到"); r += 1
    oi_r["lg"] = r; ol = {"24": f"=Hist!F{HR['oi_log']}", "25": f"=Hist!G{HR['oi_log']}", "2H": f"=Hist!N{HR['oi_log']}+mg_lg*Thesis!$C${Q4['log']}"}
    for c in FCOL: ol[c] = f"=mg_lg*{c}{rl}"
    put(PL, r, pre + "營業利益：Logistics", "₩B", ol, "#,##0.000", "FY2025 為公司新聞稿；預測＝利益率 × 營收"); r += 1
    Rr["oi_s"] = oi_r
    Rr["oi"] = r
    put(PL, r, pre + "合併營業利益", "₩B", {"23": f"=Hist!E{HR['oi']}", "24": f"=Hist!F{HR['oi']}", "25": f"=Hist!G{HR['oi']}", "1H": f"=Hist!I{HR['oi']}", "2H": f"=G{oi_r['it']}+G{oi_r['lg']}", "26": f"=F{r}+G{r}", **{c: f"={c}{oi_r['it']}+{c}{oi_r['lg']}" for c in FCOL}}, "#,##0.000", bold=True); r += 1
    Rr["chk3"] = r; put(PL, r, f"檢查：分部營業利益合計 − 合併營業利益（情境 {X_}；歷史對 Hist 公司值）", "₩B", {"24": f"=D{oi_r['it']}+D{oi_r['lg']}-D{Rr['oi']}", "25": f"=E{oi_r['it']}+E{oi_r['lg']}-E{Rr['oi']}"}, "0.000"); r += 1
    Rr["opm"] = r; put(PL, r, pre + "營業利益率", "%", {p: f"={COL[p]}{Rr['oi']}/{COL[p]}{Rr['rev']}" for p in YK}, "0.0%"); r += 1
    Rr["fin"] = r; put(PL, r, pre + "財務收益淨額", "₩B", {"23": f"=Hist!E{HR['pbt']}-Hist!E{HR['oi']}", "24": f"=Hist!F{HR['pbt']}-Hist!F{HR['oi']}", "25": f"=Hist!G{HR['pbt']}-Hist!G{HR['oi']}", "2H": "=fin_net/2", "26": "=fin_net", **{c: "=fin_net" for c in FCOL}}, "#,##0.000"); r += 1
    Rr["pbt"] = r; put(PL, r, pre + "稅前利益", "₩B", {p: f"={COL[p]}{Rr['oi']}+{COL[p]}{Rr['fin']}" for p in ["23", "24", "25", "2H", "26"] + list(FCOL)}, "#,##0.000"); r += 1
    Rr["tax"] = r; put(PL, r, pre + "所得稅", "₩B", {"23": f"=Hist!E{HR['tax']}", "24": f"=Hist!F{HR['tax']}", "25": f"=Hist!G{HR['tax']}", "2H": f"=tax*G{Rr['pbt']}", "26": f"=tax*H{Rr['pbt']}", **{c: f"=tax*{c}{Rr['pbt']}" for c in FCOL}}, "#,##0.000"); r += 1
    Rr["pf"] = r; put(PL, r, pre + "當期利益（含非控制權益）", "₩B", {p: f"={COL[p]}{Rr['pbt']}-{COL[p]}{Rr['tax']}" for p in ["23", "24", "25", "2H", "26"] + list(FCOL)}, "#,##0.000"); r += 1
    Rr["mi"] = r; put(PL, r, pre + "非控制權益損益", "₩B", {"23": f"=C{Rr['pf']}-Hist!E{HR['ni']}", "24": f"=D{Rr['pf']}-Hist!F{HR['ni']}", "25": f"=E{Rr['pf']}-Hist!G{HR['ni']}", "2H": f"=mi_r*G{Rr['pf']}", "26": f"=mi_r*H{Rr['pf']}", **{c: f"=mi_r*{c}{Rr['pf']}" for c in FCOL}}, "#,##0.000"); r += 1
    Rr["ni"] = r; put(PL, r, pre + "歸屬母公司淨利", "₩B", {p: f"={COL[p]}{Rr['pf']}-{COL[p]}{Rr['mi']}" for p in ["23", "24", "25", "2H", "26"] + list(FCOL)}, "#,##0.000", bold=True); r += 1
    Rr["sha"] = r; put(PL, r, pre + "股數（基本：流通股；無庫藏股取得假設）", "百萬股", {p: "=sh_out" for p in ["2H", "26"] + list(FCOL)}, "#,##0.000", "庫藏股取得：未找到公司計畫，不假設；股數持平"); r += 1
    Rr["eps"] = r; put(PL, r, pre + "EPS（韓元；完全稀釋；可轉債價內時 if-converted）", "韓元", {"23": f"=Hist!E{HR['eps']}", "24": f"=Hist!F{HR['eps']}", "25": f"=Hist!G{HR['eps']}", **{p: f"=({COL[p]}{Rr['ni']}+cv_mkt*cb_face*cb_cpn*(1-tax))*1000/(sh_out+cv_mkt*cb_sh)" for p in ["26"] + list(FCOL)}}, "#,##0.00", "歷史為公司揭露基本 EPS；預測為稀釋（價內：分子加回稅後可轉債利息、分母加轉換股）", bold=True); r += 1
    Rr["dps"] = r; put(PL, r, pre + "每股股利（配息率 × 基本 EPS）", "韓元", {"24": 2900, "25": FN.OTHER["dps25"], **{p: f"=payout*{COL[p]}{Rr['ni']}*1000/sh_out" for p in ["26"] + list(FCOL)}}, "#,##0.0", "FY2024、FY2025 為公司揭露"); r += 1
    PR[X_] = Rr; r += 1
B = PR["B"]; SC_ = {"23": "C", "24": "D", "25": "E", "26": "H", 27: "I", 28: "J", 29: "K", 30: "L", 31: "M", 32: "N"}
IS = {}; ISK = ["23", "24", "25", "26", 27, 28, 29, 30, 31, 32]; ISC = dict(zip(ISK, "CDEFGHIJKL"))
PL.cell(r, 1, "標準損益表（GAAP；K-IFRS 口徑；₩B，EPS 韓元）：FY2023A–FY2025A 實績、FY2026E–FY2032E 情境 B（基準）。預測期營業成本、毛利由營業費用率（FY2025 實績持平）推算：營業利益來自分部加總，營業費用＝費用率 × 營收，毛利＝營業利益＋營業費用，營業成本為殘差（Assumed；不改營業利益與淨利）。").font = BOLD; IS["note"] = r; r += 1
IS["hdr"] = r; hdr(PL, r, ["項目", "單位", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"]); r += 1
HA = {"23": "E", "24": "F", "25": "G"}
def isr(key, label, unit, f, fmt="#,##0.0"):
    global r
    IS[key] = r; PL.cell(r, 1, label); PL.cell(r, 2, unit)
    for p, c in ISC.items(): x = PL[f"{c}{r}"]; x.value = f(p, c, SC_[p]); x.number_format = fmt
    r += 1
isr("rev", "營收", "₩B", lambda p, c, m: f"={m}{B['rev']}")
isr("yoy", "營收年增率", "%", lambda p, c, m: (f"={c}{IS['rev']}/Hist!D{HR['rev']}-1" if p == "23" else f"={c}{IS['rev']}/{chr(ord(c)-1)}{IS['rev']}-1"), "0.0%")
isr("cogs", "營業成本", "₩B", lambda p, c, m: (f"=Hist!{HA[p]}{HR['cogs']}" if p in HA else f"={c}{IS['rev']}-{c}{IS['rev']+3}"))
isr("gp", "毛利", "₩B", lambda p, c, m: (f"=Hist!{HA[p]}{HR['gp']}" if p in HA else f"={m}{B['oi']}+{c}{IS['rev']+5}"))
isr("gm", "毛利率", "%", lambda p, c, m: f"={c}{IS['gp']}/{c}{IS['rev']}", "0.0%")
isr("opx", "營業費用（含其他損益淨額）", "₩B", lambda p, c, m: (f"={c}{IS['gp']}-{c}{IS['gp']+3}" if p in HA else f"=sga_r*{c}{IS['rev']}"))
isr("oi", "營業利益", "₩B", lambda p, c, m: f"={m}{B['oi']}")
isr("opm", "營業利益率", "%", lambda p, c, m: f"={c}{IS['oi']}/{c}{IS['rev']}", "0.0%")
isr("oth", "其他收入（淨額；財務收益淨額）", "₩B", lambda p, c, m: f"={m}{B['fin']}")
isr("pbt", "稅前利益", "₩B", lambda p, c, m: f"={m}{B['pbt']}")
isr("tax", "所得稅", "₩B", lambda p, c, m: f"={m}{B['tax']}")
isr("ni", "稅後淨利（歸屬母公司）", "₩B", lambda p, c, m: f"={m}{B['ni']}")
isr("nm", "淨利率", "%", lambda p, c, m: f"={c}{IS['ni']}/{c}{IS['rev']}", "0.0%")
isr("eps", "EPS（完全稀釋，韓元；歷史為公司揭露基本 EPS）", "韓元", lambda p, c, m: f"={m}{B['eps']}", "#,##0.00")
PL.cell(r, 1, "比率區").font = BOLD; IS["ratio"] = r; r += 1
isr("r_yoy", "營收年增率", "%", lambda p, c, m: f"={c}{IS['yoy']}", "0.0%"); isr("r_gm", "毛利率", "%", lambda p, c, m: f"={c}{IS['gm']}", "0.0%"); isr("r_opm", "營業利益率", "%", lambda p, c, m: f"={c}{IS['opm']}", "0.0%")
isr("r_nm", "淨利率", "%", lambda p, c, m: f"={c}{IS['nm']}", "0.0%")
isr("r_niy", "淨利年增率", "%", lambda p, c, m: (f"={c}{IS['ni']}/Hist!E{HR['ni']}-1" if p == "23" else f"={c}{IS['ni']}/{chr(ord(c)-1)}{IS['ni']}-1"), "0.0%")
PL.cell(r + 1, 1, "核對（應為零）").font = BOLD; IS["chk"] = r + 1; r += 2
isr("k1", "營收 − 營業成本 − 毛利", "₩B", lambda p, c, m: f"={c}{IS['rev']}-{c}{IS['cogs']}-{c}{IS['gp']}", "0.000")
isr("k2", "毛利 − 營業費用 − 營業利益", "₩B", lambda p, c, m: f"={c}{IS['gp']}-{c}{IS['opx']}-{c}{IS['oi']}", "0.000")
isr("k3", "稅前 − 所得稅 − 非控制權益 − 淨利（FY2023A–FY2025A 對公司揭露）", "₩B", lambda p, c, m: f"={c}{IS['pbt']}-{c}{IS['tax']}-{m}{B['mi']}-{c}{IS['ni']}", "0.000")
PR["IS"] = IS
# ===================================== CF
widths(CF)
CF["A1"] = "CF — 現金流與收支關卡（₩B；三情境）。自由現金流＝當期利益＋折舊攤銷（扣租賃本金償還後）＋AI 資料中心折舊 − 資本支出（現金，含 AI 資料中心自有部分）− 營運資金增加；租賃現金成本視為營業費用，淨債務不另加租賃（G2-5）。起點＝2026-09-30 現金與短期金融商品（2H26E 欄扣 3Q26 已實現自由現金流），2H26E 為第一欄。"
r = 4; CR = {}
for X_ in "ABC":
    head(CF, r, f"情境 {X_}" + ("（基準）" if X_ == "B" else "")); r += 1; Rr = {}; p_ = PR[X_]; E = SC[X_]
    cols = ["G"] + list(FCOL)
    prv = lambda c: ("H" if c == "I" else chr(ord(c) - 1))
    def cr(k, label, f, fmt="#,##0.0", note=None, bold=False):
        global r
        Rr[k] = r; put(CF, r, label, "₩B", {c: f(c) for c in cols}, fmt, note, bold); r += 1
    cr("ni", "當期利益", lambda c: f"=PL!{c}{p_['pf']}")
    cr("da", "折舊攤銷（扣租賃本金償還後）＋AI 資料中心折舊", lambda c: (f"=da_r*PL!{c}{p_['rev']}" + ("" if c == "G" else f"+Thesis!{c}{E['dda']}")))
    cr("cx", "資本支出（現金，有形＋無形＋AI 資料中心自有部分）", lambda c: (f"=capex_r*PL!{c}{p_['rev']}" + ("" if c == "G" else f"+Thesis!{c}{E['dcx']}")))
    cr("wc", "營運資金增加", lambda c: ("=wc_k*(PL!H%d-PL!E%d)/2" % (p_["rev"], p_["rev"])) if c == "G" else f"=wc_k*(PL!{c}{p_['rev']}-PL!{prv(c)}{p_['rev']})")
    cr("fcf", "自由現金流（租賃作營業成本口徑）", lambda c: f"={c}{Rr['ni']}+{c}{Rr['da']}-{c}{Rr['cx']}-{c}{Rr['wc']}", bold=True)
    cr("div", "股利（2H26E：FY2026 股利於 2027 春支付，現金流在 FY2027 欄；此欄為 0）", lambda c: ("=0" if c == "G" else f"=payout*PL!{prv(c)}{p_['ni']}"))
    cr("fcfd", "自由現金流扣股利", lambda c: f"={c}{Rr['fcf']}-{c}{Rr['div']}", bold=True)
    cr("cend", "期末現金與短期金融商品（自 2026-09-30 滾動，2H26E 扣 3Q26 已實現 q3_fcf；債務持平）", lambda c: (f"=cash_0+sti_k*sti_0+G{Rr['fcfd']}-IF(val_date>=DATE(2026,9,30),q3_fcf,0)" if c == "G" else f"={'G' if c=='I' else chr(ord(c)-1)}{r}+{c}{Rr['fcfd']}"))
    cr("nc", "淨現金（現金＋短期金融商品 − 可轉債面額（未轉換時）；2026-09-30 起）", lambda c: f"={c}{Rr['cend']}-IF(cv_mkt=1,0,cb_face)")
    CR[X_] = Rr; r += 1
GATE = r
CF.cell(r, 1, "收支關卡：FY2027E–FY2031E 自由現金流扣股利合計（A／B／C，₩B）").font = BOLD
for j, X_ in enumerate("ABC"): c = CF.cell(r, 2 + j, f"=SUM(I{CR[X_]['fcfd']}:M{CR[X_]['fcfd']})"); c.number_format = "#,##0.0"
r += 1
CF.cell(r, 1, "最低年末現金與短期金融商品（2H26E–FY2031E，A／B／C）")
for j, X_ in enumerate("ABC"): CF.cell(r, 2 + j, f"=MIN(G{CR[X_]['cend']}:M{CR[X_]['cend']})").number_format = "#,##0.0"
GATE_MIN = r; r += 1
CF.cell(r, 1, "檢查：資本支出率 ≥ 折舊率 ×(1＋g)（稅後永續年）"); CF.cell(r, 2, '=IF(capex_r>=da_r*(1+MIN(g_tv,rf)),"通過","不通過")'); CHK_CX = r
# ===================================== Val
V["A1"] = "Val — 估值：DCF（FCFF，明確期到 FY2032，期中折現，評價日 2026-09-30＝最近資產負債表日；2H26E 欄只計 4Q26E＝模型 2H26E FCFF − 3Q26 已實現）與 Comparable（同業中位 P/S × 歷史相對倍數 × 目標時點 TTM 營收）各半；情境權重 25／50／25（In 頁）。目標價為股價基準日起 12 個月。"
V["A2"] = "Comparable 不做分部加總：分部營業利益只有物流為公司揭露，同業無分部可比倍數（原則第 4 節，README 寫明）。可轉債：DCF 價內時 if-converted（股數加轉換股、債務不計，不重複計）、否則扣面額；Comparable P/S 主腿為股權口徑，不扣面額（募得現金也不在這條腿內），轉換與否只決定股數（轉換：含轉換股；不轉換：77.35 百萬股）；兩腿各以同一檢定（每股價值 > 轉換價）判定。"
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
vrow("emkt", "股權市值（現價 ×（流通股數＋價內時轉換股），₩B）", "=px*(sh_out+cv_mkt*cb_sh)/1000", fmt="#,##0.0", note="價內時可轉債視為權益（if-converted）")
vrow("dmkt", "債務（價內時 0，否則可轉債面額；＋另加租賃，₩B）", "=IF(cv_mkt=1,0,cb_face)+lease_v", fmt="#,##0.0")
vrow("ke", "股權成本 ke＝rf＋β×ERP", "=rf+beta*erp", fmt="0.00%")
vrow("kdat", "稅後負債成本", "=kd*(1-tax)", fmt="0.00%")
vrow("g", "永續成長率 g＝MIN(g 上限, rf)", "=MIN(g_tv,rf)", fmt="0.00%")
vrow("wacc", "WACC", f"=(B{VR['emkt']}*B{VR['ke']}+B{VR['dmkt']}*B{VR['kdat']})/(B{VR['emkt']}+B{VR['dmkt']})+wacc_adj", fmt="0.00%")
vrow("ronic", "RONIC", f"=B{VR['wacc']}+ronic_sp", fmt="0.00%")
vrow("stub", "評價日至 2026-12-31 期間（年；v0.3 評價日 9-30 時為 4Q26E）", "=(DATE(2026,12,31)-val_date)/365", fmt="0.000")
vrow("tau", "評價日至目標時點（年）", "=(tp_date-val_date)/365", fmt="0.000")
vrow("dps_t", "持有期間每股股利（FY2026 股利於 2027 春支付，韓元）", f"=PL!H{PR['B']['dps']}", fmt="#,##0.0", note="情境 B 的 FY2026E DPS（現價日尚未除權）；FY2027 股利於目標時點後")
r += 1
FC_ = {}
for X_ in "ABC":
    hdr(V, r, [f"DCF 情境 {X_}（₩B）", "", "", "", "", "", "2H26E", "", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E", "終值"]); r += 1; p_ = PR[X_]; Rr = {}; E = SC[X_]
    cols = ["G", "I", "J", "K", "L", "M", "N"]
    prv = lambda c: ("H" if c == "I" else chr(ord(c) - 1))
    def fr(k, label, f, fmt="#,##0.0", tv=None):
        global r
        Rr[k] = r; V.cell(r, 1, label)
        for c in cols: V[f"{c}{r}"] = f(c); V[f"{c}{r}"].number_format = fmt
        if tv: V[f"O{r}"] = tv; V[f"O{r}"].number_format = fmt
        r += 1
    fr("rev", "營收", lambda c: f"=PL!{c}{p_['rev']}")
    fr("ebit", "營業利益（EBIT）", lambda c: f"=PL!{c}{p_['oi']}")
    fr("nopat", "NOPAT＝EBIT×(1−稅率)", lambda c: f"={c}{Rr['ebit']}*(1-tax)", tv=f"=N{r}*(1+$B${VR['g']})")
    fr("da", "＋折舊攤銷（扣租賃本金償還後；含 AI 資料中心折舊）", lambda c: f"=da_r*{c}{Rr['rev']}" + ("" if c == "G" else f"+Thesis!{c}{E['dda']}"))
    fr("cx", "−資本支出（含 AI 資料中心自有部分）", lambda c: f"=capex_r*{c}{Rr['rev']}" + ("" if c == "G" else f"+Thesis!{c}{E['dcx']}"))
    # v0.4：租賃不列債務 → 租賃利息也要扣；隨營收放大；2H26E 欄只計 4Q26E 一季（3Q26 的利息已在已實現營業現金流內）；lease_v>0（全額列債務）時不重複扣
    fr("li", "−租賃利息（稅後；租賃負債 × 利率，隨營收放大）", lambda c: (f"=IF(lease_v>0,0,({H_('b_lease_c','N')}+{H_('b_lease_l','N')})*lease_ir*(1-tax)" + ("/4)" if c == "G" else f"*{c}{Rr['rev']}/PL!H{p_['rev']})")), tv=f"=N{r}*(1+$B${VR['g']})")
    fr("wc", "−營運資金增加", lambda c: ("=wc_k*(PL!H%d-PL!E%d)/2" % (p_["rev"], p_["rev"])) if c == "G" else f"=wc_k*({c}{Rr['rev']}-" + (f"PL!H{p_['rev']})" if c == "I" else f"{prv(c)}{Rr['rev']})"))
    fr("ytd", "−評價日前已實現 FCFF（2H26E 欄＝3Q26A q3_fcff；其餘 0）", lambda c: "=IF(val_date>=DATE(2026,9,30),q3_fcff,0)" if c == "G" else "=0")
    fr("fcff", "FCFF（2H26E 欄＝4Q26E：扣已實現段）", lambda c: f"={c}{Rr['nopat']}+{c}{Rr['da']}-{c}{Rr['cx']}-{c}{Rr['li']}-{c}{Rr['wc']}-{c}{Rr['ytd']}", tv=f"=(O{Rr['nopat']}*(1-$B${VR['g']}/$B${VR['ronic']})-O{Rr['li']})/($B${VR['wacc']}-$B${VR['g']})")
    fr("t", "折現年數（期中）", lambda c: {"G": f"=$B${VR['stub']}/2", "I": f"=$B${VR['stub']}+0.5", "J": f"=$B${VR['stub']}+1.5", "K": f"=$B${VR['stub']}+2.5", "L": f"=$B${VR['stub']}+3.5", "M": f"=$B${VR['stub']}+4.5", "N": f"=$B${VR['stub']}+5.5"}[c], "0.000", tv=f"=$B${VR['stub']}+6")
    fr("pv", "現值", lambda c: f"={c}{Rr['fcff']}/(1+$B${VR['wacc']})^{c}{Rr['t']}", tv=f"=O{Rr['fcff']}/(1+$B${VR['wacc']})^O{Rr['t']}")
    fr("pvn", "其中 NOPAT 部分現值（反向 DCF 用；2H26E 欄扣 3Q26A 營業利益 × (1 − 稅率)）", lambda c: (f"=({c}{Rr['nopat']}-IF(val_date>=DATE(2026,9,30),{H_('oi','N')}*(1-tax),0))/(1+$B${VR['wacc']})^{c}{Rr['t']}" if c == "G" else f"={c}{Rr['nopat']}/(1+$B${VR['wacc']})^{c}{Rr['t']}"), tv=f"=O{Rr['nopat']}*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^O{Rr['t']}")
    def blk(k, label, f, fmt="#,##0.0"):
        global r
        Rr[k] = r; V.cell(r, 1, label); V[f"B{r}"] = f; V[f"B{r}"].number_format = fmt; r += 1
    blk("ev", f"企業價值 EV（情境 {X_}）", f"=SUM(G{Rr['pv']}:O{Rr['pv']})")
    blk("tvs", "終值占 EV", f"=O{Rr['pv']}/B{Rr['ev']}", "0.0%")
    blk("eqp", "股權價值（可轉債前）＝EV＋現金＋短期金融商品×比例＋長期金融商品×比例（基準 1）＋投資性不動產−質押定存−另加租賃−非控制權益", f"=B{Rr['ev']}+cash_0+sti_k*sti_0+lti_k*lti_0+prop_inv-pledge-lease_v-mi_0")
    blk("cv", "可轉債價內檢定（1＝轉換：可轉債前每股價值 > 轉換價）", f"=IF(OR(conv_on=2,AND(conv_on=1,B{Rr['eqp']}*1000/(sh_out+cb_sh)>cb_px)),1,0)", "0")
    blk("shd", "評價日稀釋股數（流通股＋轉換股×檢定）", f"=sh_out+B{Rr['cv']}*cb_sh", "#,##0.000")
    blk("eq", "股權價值＝可轉債前股權價值 −（未轉換時）可轉債面額", f"=B{Rr['eqp']}-IF(B{Rr['cv']}=1,0,cb_face)")
    blk("v0", "每股價值（評價日，韓元）", f"=B{Rr['eq']}*1000/B{Rr['shd']}", "#,##0")
    blk("vt", f"DCF 情境 {X_} 每股價值推到目標時點（×(1+ke)^期間 − 股利；0 為下限）", f"=MAX(0,B{Rr['v0']}*(1+$B${VR['ke']})^$B${VR['tau']}-$B${VR['dps_t']})", "#,##0")
    FC_[X_] = Rr; r += 1
hdr(V, r, ["結論", "數值", "情境 A", "情境 C", "說明"]); r += 1
vrow("px", "現價（韓元）", "=px", fmt="#,##0")
V.cell(VR["px"], 5, '="現價日 "&TEXT(px_date,"yyyy-mm-dd")&"（逾期標示見 README 市場資料日期）"')
vrow("tpdcf", "DCF 目標價（情境加權）", f"=tp_wA*B{FC_['A']['vt']}+tp_wB*B{FC_['B']['vt']}+tp_wC*B{FC_['C']['vt']}", f"=B{FC_['A']['vt']}", f"=B{FC_['C']['vt']}", fmt="#,##0", note="情境 A（C 欄）、情境 C（D 欄）；情境 B 見上方")
vrow("om", "NTM EPS 權重 ω（現價日起 12 個月中 FY2026 的占比）", "=(DATE(2026,12,31)-px_date)/365", fmt="0.000")
vrow("ntmB", "NTM EPS（現價日起 12 個月；情境 B；稀釋）", f"=$B${VR['om']}*PL!H{PR['B']['eps']}+(1-$B${VR['om']})*PL!I{PR['B']['eps']}", fmt="#,##0.00", note="FY2026E 與 FY2027E 依日數加權；僅用於現行前瞻 P/E 對照列")
vrow("f_ttm", "TTM 營收權重 f（目標時點 TTM 中 FY2026 的占比：2026-12-31 − (目標時點 − 365)）", "=(DATE(2026,12,31)-(tp_date-365))/365", fmt="0.000")
for X_ in "ABC": vrow("ttm" + X_, f"目標時點 TTM 營收（十億韓元；情境 {X_}）", f"=$B${VR['f_ttm']}*PL!H{PR[X_]['rev']}+(1-$B${VR['f_ttm']})*PL!I{PR[X_]['rev']}", fmt="#,##0.0", note=FM("FY2026E 與 FY2027E 依日數加權（目標時點 ", X('TEXT(tp_date,"yyyy-mm-dd")'), " 的 TTM）"))
vrow("sh_t", "評價日稀釋股數（百萬股；流通股，未含轉換股；轉換股依情境檢定加入）", "=sh_out", fmt="#,##0.000")
def cpf(ttm, rel):   # Comparable 每股：P/S 主腿為股權口徑（市值＝P/S × 營收），不扣非控制權益（nci_cmp＝1 時才扣）、不扣可轉債面額（面額與其募得現金皆不在這條腿內）；
    E_ = f"MAX(0,ps_med*{rel}*{ttm}-nci_cmp*mi_0)"   # 轉換與否只決定股數：轉換（含 conv_on＝2 一律轉換）用含轉換股的股數，否則用流通股
    return f"IF(OR(conv_on=2,AND(conv_on=1,{E_}*1000/(sh_out+cb_sh)>cb_px)),{E_}*1000/(sh_out+cb_sh),{E_}*1000/sh_out)"
for X_ in "ABC":
    vrow("cp" + X_, f"Comparable 每股（情境 {X_}；rel_mult＝1.00 未調整；P/S 主腿）", "=" + cpf(f"B{VR['ttm'+X_]}", "1"), fmt="#,##0")
    vrow("cr" + X_, f"Comparable 每股（情境 {X_}；相對倍數調整後）", "=" + cpf(f"B{VR['ttm'+X_]}", "rm_adj"), fmt="#,##0")
vrow("comp_raw", "Comparable 目標價（主腿：同業中位 P/S × 本公司目標時點 TTM 營收 ÷ 基本流通股數，rel_mult＝1.00 未調整，情境加權）", f"=tp_wA*B{VR['cpA']}+tp_wB*B{VR['cpB']}+tp_wC*B{VR['cpC']}", fmt="#,##0", note="P/S 口徑與 PS／PSG 相對值同口徑（G6）；同業 P/S 取 " + PPF + "；股權口徑，不加淨現金、不扣淨債務，只扣非控制權益；可轉債面額不扣，轉換檢定只決定股數（轉換含轉換股，不轉換 77.35 百萬股）")
vrow("tpcomp", "Comparable 目標價（相對倍數調整後）", f"=tp_wA*B{VR['crA']}+tp_wB*B{VR['crB']}+tp_wC*B{VR['crC']}", fmt="#,##0", note="係數取歷史相對倍數 geo_base（In 頁 rm_adj，Derived；只用 PS 讀數）；非控制權益不扣（In 頁 nci_cmp＝0；市值型倍數得到的已是母公司股東價值）；可轉債面額不扣；P/S 主腿每股價值 > 轉換價才用含轉換股的股數，否則用流通股")
vrow("tp", "目標價（DCF 與 Comparable 加權）", f"=w_dcf*B{VR['tpdcf']}+(1-w_dcf)*B{VR['tpcomp']}", fmt="#,##0", bold=True)
vrow("up", "上檔空間：加權目標價", f"=B{VR['tp']}/px-1", fmt="+0.0%;-0.0%", note="目標價為股價基準日起 12 個月；折現期間自評價日起（見上方），上檔空間不是年化報酬")
vrow("upd", "上檔空間：DCF", f"=B{VR['tpdcf']}/px-1", fmt="+0.0%;-0.0%")
vrow("upc", "上檔空間：Comparable", f"=B{VR['tpcomp']}/px-1", fmt="+0.0%;-0.0%")
vrow("tier", "估值評等（只看上檔空間）", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))', fmt="@", note="級距：> +50%、> +25%、≥ −25%、≥ −50%（原則第 10 節第 24 條）")
vrow("gate", "入不敷出判定用：收支關卡合計（情境 B，₩B）", f"=CF!C{GATE}", fmt="#,##0.0")
vrow("gate_t", "入不敷出判定", f'=IF(B{VR["gate"]}<0,"不通過","通過")', fmt="@")
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate"]}<0,OR(B{VR["tier"]}="買進",B{VR["tier"]}="強力買進")),"收支不足",B{VR["tier"]})', fmt="@", bold=True)
vrow("cons", "賣方目標價（大和、iM 證券各 270,000，2026-10-29；Interested-party，2 家，只作對照）", 270000, fmt="#,##0")
V.cell(VR["cons"], 3, "家數"); V.cell(VR["cons"], 4, 2)
vrow("scen_up", "情境目標價 A／B／C（加權＝w×DCF＋(1−w)×Comparable）", None)
for j, X_ in enumerate("ABC"): V.cell(VR["scen_up"], 2 + j, f"=w_dcf*B{FC_[X_]['vt']}+(1-w_dcf)*B{VR['cr'+X_]}").number_format = "#,##0"
vrow("pe_now", "本公司現行前瞻 P/E（現價 ÷ 情境 B NTM EPS；稀釋；同業前瞻 P/E 未找到，無中位數可比）", f"=px/B{VR['ntmB']}", fmt="0.0", note="只作對照：同業前瞻 P/E 本輪未取得；Comparable 主腿為 P/S")
vrow("gap_dcf_cmp", "DCF 與 Comparable 落差（韓元）＝DCF − Comparable", f"=B{VR['tpdcf']}-B{VR['tpcomp']}", fmt="#,##0")
vrow("ps_eff", "主腿有效 P/S（同業中位 P/S × rel_mult）", "=ps_med*rm_adj", fmt="0.00")
vrow("impl_ps", "DCF 隱含 P/S（DCF 目標價 × 稀釋股數 ÷ 情境 B 目標時點 TTM 營收；稀釋股數含價內轉換股）", f"=B{VR['tpdcf']}*(sh_out+cv_mkt*cb_sh)/1000/B{VR['ttmB']}", fmt="0.00")
vrow("gap_pe", "  其中：倍數差（DCF 隱含 P/S − 主腿有效 P/S）× 情境 B 目標時點 TTM 營收 ÷ 稀釋股數", f"=(B{VR['impl_ps']}-B{VR['ps_eff']})*B{VR['ttmB']}*1000/(sh_out+cv_mkt*cb_sh)", fmt="#,##0", note="落差來源：P/S 主腿股權口徑不計淨現金（淨現金約占市值一半），DCF 計入；另有折現率、終值、時點（DCF 自評價日、Comparable 為目標時點）、股票薪酬（未揭露）")
vrow("impl_pe", "DCF 隱含 NTM P/E", f"=B{VR['tpdcf']}/B{VR['ntmB']}", fmt="0.0")
vrow("wdcf_sh", "加權目標價中 DCF 貢獻／Comparable 貢獻（韓元/股）", f"=w_dcf*B{VR['tpdcf']}", f"=(1-w_dcf)*B{VR['tpcomp']}", fmt="#,##0")
# v0.4：評等對照（活公式；不進加權目標價）：B＝目標價、C＝上檔空間、D＝評等、E＝相對倍數
V.cell(r, 1, "評等對照（B＝目標價；C＝上檔空間；D＝評等；E＝相對倍數；不進加權目標價）").font = BOLD; r += 1
def altrow(k, label, f, e=None):
    vrow(k, label, f, fmt="#,##0"); rr = VR[k]
    V[f"C{rr}"] = f"=B{rr}/px-1"; V[f"C{rr}"].number_format = "+0.0%;-0.0%"
    V[f"D{rr}"] = f'=IF(C{rr}>0.5,"強力買進",IF(C{rr}>0.25,"買進",IF(C{rr}>=-0.25,"中立",IF(C{rr}>=-0.5,"放空","強力放空"))))'
    if e is not None: V[f"E{rr}"] = e; V[f"E{rr}"].number_format = "0.000"
for k_, lab_, e_ in (("alt_one", "加權，相對倍數＝1（不採用：三星 SDS 五年來從未到過同業中位）", "=1"), ("alt_now", "加權，相對倍數＝本公司現行相對值", f"={OWN_PS}/ps_med"), ("alt_last", "加權，相對倍數＝最近一季（2026-06-30）", _RM["groups"]["all"]["ps_series"][-1]["rel"])):
    altrow(k_, lab_, "=w_dcf*B%d+(1-w_dcf)*(%s)" % (VR["tpdcf"], "+".join("tp_w%s*%s" % (x, cpf(f"B{VR['ttm'+x]}", f"E{r}")) for x in "ABC")), e_)
altrow("alt_dcf", "只看 DCF", f"=B{VR['tpdcf']}"); altrow("alt_comp", "只看同業比較", f"=B{VR['tpcomp']}")
vrow("rm_flip", "評等分界的相對倍數（高於此值為中立；其他輸入不變；股數含可轉債轉換股）", f"=((0.75*px-w_dcf*B{VR['tpdcf']})/(1-w_dcf)*(sh_out+cb_sh)/1000+nci_cmp*mi_0)/(ps_med*(tp_wA*B{VR['ttmA']}+tp_wB*B{VR['ttmB']}+tp_wC*B{VR['ttmC']}))", fmt="0.000")
V.column_dimensions["A"].width = 70; V.column_dimensions["E"].width = 60
VAL_END = r
# ===================================== RevDCF
RV["A1"] = "RevDCF — 反向 DCF：現價隱含什麼（情境 B；封閉解：FCFF 對營業利益線性，解營業利益縮放倍數使目標價＝現價；可轉債轉換狀態沿用情境 B 檢定）"
RV["A2"] = "解法：每股目標價＝MAX(0, [(λ×NOPAT 現值＋其餘現值＋淨現金)×1000÷稀釋股數]×(1+ke)^τ − 股利)；令其＝現價，λ 為所有預測年營業利益的共同縮放倍數（含終值）。"
RVR = {}; Bf = FC_["B"]; r = 4
def rv(k, label, f, fmt="#,##0.00"):
    global r
    RVR[k] = r; RV.cell(r, 1, label); RV[f"B{r}"] = f; RV[f"B{r}"].number_format = fmt; r += 1
rv("pn", "NOPAT 部分現值（含終值，₩B）", f"=SUM(Val!G{Bf['pvn']}:O{Bf['pvn']})", "#,##0.0")
rv("po", "其餘現值（折舊 − 資本支出 − 租賃利息 − 營運資金，₩B）", f"=SUM(Val!G{Bf['pv']}:N{Bf['pv']})+Val!O{Bf['pv']}-SUM(Val!G{Bf['pvn']}:O{Bf['pvn']})", "#,##0.0")
rv("nc", "淨現金與非營業項目（₩B；未轉換時扣可轉債面額）", f"=cash_0+sti_k*sti_0+lti_k*lti_0+prop_inv-pledge-lease_v-mi_0-IF(Val!B{Bf['cv']}=1,0,cb_face)", "#,##0.0")
rv("v0", "現價隱含的評價日每股價值（韓元）＝(現價＋股利)÷(1+ke)^τ", f"=(px+Val!B{VR['dps_t']})/(1+Val!B{VR['ke']})^Val!B{VR['tau']}", "#,##0")
rv("lam", "隱含營業利益縮放倍數 λ", f"=(B{RVR['v0']}*Val!B{Bf['shd']}/1000-B{RVR['nc']}-B{RVR['po']})/B{RVR['pn']}", "0.000")
rv("m0", "模型 FY2032E 營業利益率（情境 B）", f"=PL!N{PR['B']['opm']}", "0.0%")
rv("m1", "現價隱含 FY2032E 營業利益率（＝模型 × λ）", f"=B{RVR['m0']}*B{RVR['lam']}", "0.0%")
rv("oi0", "模型 FY2032E 營業利益（₩B）", f"=PL!N{PR['B']['oi']}", "#,##0.0")
rv("oi1", "現價隱含 FY2032E 營業利益（₩B）", f"=B{RVR['oi0']}*B{RVR['lam']}", "#,##0.0")
rv("pe1", "現價 ÷ 情境 B NTM EPS（現行前瞻 P/E，模型口徑）", f"=px/Val!B{VR['ntmB']}", "0.0")
rv("pe2", "本公司現行 P/S（市值 ÷ TTM 營收，peer_ps 檔）", f"={OWN_PS}", "0.00")
rv("pe3", "Comparable 單法目標價 ÷ 現價", f"=Val!B{VR['tpcomp']}/px", "0.00")
RV["A20"] = f'="現價隱含 FY2032E 營業利益率 "&TEXT(B{RVR["m1"]},"0.0%")&"，模型 "&TEXT(B{RVR["m0"]},"0.0%")&"；現價"&IF(B{RVR["lam"]}>1,"高於","低於")&"模型 DCF 所需的利潤（λ＝"&TEXT(B{RVR["lam"]},"0.00")&"）。"'
RV["A21"] = f'="現金流折現法：支持現價需要 FY2032E 營業利益 ₩"&TEXT(B{RVR["oi1"]},"#,##0")&"B（模型 ₩"&TEXT(B{RVR["oi0"]},"#,##0")&"B）；對照：現行前瞻 P/E "&TEXT(B{RVR["pe1"]},"0.0")&" 倍，P/S "&TEXT(B{RVR["pe2"]},"0.00")&" 倍。"'
RV.column_dimensions["A"].width = 80
# ===================================== Val：同業 P/S（G2-6）
r = VAL_END + 1
V.cell(r, 1, "同業 P/S（Comparable 主腿；" + PPF + "，市值÷最新 TTM 營收；價格日目標 " + _PSQ + "，非此日者標逾期）").font = BOLD; r += 1
hdr(V, r, ["同業", "價格日", "P/S", "來源", "價格日（日期）", "逾期", "會計準則與計價", "口徑"]); r += 1
PS_A = r
GAAPS = {"NRI": "IFRS；JPY", "FUJITSU": "IFRS；JPY", "NEC": "IFRS；JPY", "TIS": "IFRS；JPY", "BIPROGY": "J-GAAP；JPY", "ACN": "US GAAP；USD", "CTSH": "US GAAP；USD", "INFY": "IFRS；USD"}
for nm_, fq_, ps_, src_ in PSPEERS:
    V.cell(r, 1, nm_); V.cell(r, 2, fq_); V.cell(r, 3, ps_).number_format = "0.00"; V.cell(r, 4, src_); V.cell(r, 5, datetime.date.fromisoformat(fq_)).number_format = "yyyy-mm-dd"
    V.cell(r, 6, f'=IF(ABS(NETWORKDAYS(E{r},px_date))-1>2,"逾期","")'); V.cell(r, 7, GAAPS[nm_]); V.cell(r, 8, "股權口徑：市值 ÷ TTM 營收；與本公司同為股權口徑，P/S 不受租賃處理影響"); r += 1
PS_B = r - 1; VR["ps_a"], VR["ps_b"] = PS_A, PS_B
IN[f"E{IN_ROW['ps_med']}"] = f"=MEDIAN(Val!C{PS_A}:C{PS_B})"
V.cell(r, 1, "同業 P/S 中位數"); V.cell(r, 3, f"=MEDIAN(C{PS_A}:C{PS_B})").number_format = "0.00"; VR["ps_medrow"] = r; r += 1
V.cell(r, 1, "同業逾期家數（價格日與股價基準日相差 > 2 個交易日）"); V.cell(r, 3, f'=COUNTIF(F{PS_A}:F{PS_B},"逾期")'); VR["ps_old"] = r; r += 1
V.cell(r, 1, "本公司現行 P/S（peer_ps 檔：市值 ÷ 最新 TTM 營收）"); V.cell(r, 3, OWN_PS).number_format = "0.00"; VR["ps_own"] = r; r += 1
V.cell(r, 1, "本公司現行 P/S ÷ 同業中位 P/S（隱含需相對重估 = 比值 − 1；歷史相對倍數見 In 頁 rm_adj）"); V.cell(r, 3, f"=C{VR['ps_own']}/C{VR['ps_medrow']}").number_format = "0.00"; V.cell(r, 4, f"=C{r}-1").number_format = "+0%;-0%"; VR["ps_ratio"] = r; r += 1
# ===================================== Recon
RC["A1"] = "Recon — 對帳：本模型 vs 公司指引與市場共識（指引與共識為 Interested-party；找不到者寫「未找到」；口徑不同者不判定差異；₩B）。"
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
rch("h1", "1. 合併層：FY2027E（情境 B；曆年）")
Bm = PR["B"]
rcrow("rev27", "營收", [f"=PL!I{Bm['rev']}", "未找到", "未找到", "—", "公司無營收指引；口頭：IT Services FY2027 兩位數成長、物流持平或小幅增加（Interested-party，法說 2026-10-29）；共識營收未找到"])
rcrow("oi27", "營業利益", [f"=PL!I{Bm['oi']}", G(FN.OTHER["tgt_oi27"]), G(FN.OTHER["oi27_ls"]), "LS 證券（2026-10-29；另 AlphaDistill 1,020.0，非券商）", "公司口頭目標「1 兆韓元以上」（Interested-party）；本模型以最近兩季分部利益率持平推，不向目標收斂"])
rcrow("ni27", "歸屬母公司淨利", [f"=PL!I{Bm['ni']}", "未找到", G(FN.OTHER["ni27_hana"]), "Hana 證券 854.0（另 iM 865.0、AlphaDistill 790.0；2026-10-29）", "賣方分析師與 AI 分析師，Interested-party"])
rcrow("eps27", "EPS（韓元；稀釋）", [f"=PL!I{Bm['eps']}", "未找到", "未找到", "—", "共識 EPS 未找到"])
rcrow("dps27", "每股股利（韓元）", [f"=PL!I{Bm['dps']}", "未找到", "未找到", "—", "FY2025 DPS 3,190（Verified）；本模型＝配息率 × EPS"])
rcrow("gap", "營業利益：本模型 − 公司目標（₩B；由公式組字）", [f"=B{RCR['oi27']}-C{RCR['oi27']}", None, None, None, "公司目標為下限語氣（以上）；差距來源見 Thesis 與 PL"])
rcrow("q4", "4Q26E IT Services 營收：本模型 − (3Q26A＋公司口頭增量 200.0)（₩B）", [f"=Thesis!C{Q4['siito']}+Thesis!C{Q4['cloud']}-({H_('it','N')}+200)", None, None, None, "公司口頭：4Q26 IT Services 較 3Q26 增加 200 十億以上（Interested-party）；本模型不反推，列示落差"])
rch("h2", "2. 共識與目標價")
rcrow("c1", "賣方目標價（韓元）", [f"=Val!B{VR['tp']}", None, 270000, "大和、iM 證券各 270,000（2026-10-29）；韓國投資證券 290,000（2026-07-13，財報前）；AlphaDistill 245,000（AI 分析師）", "只作歷史對照，Interested-party：賣方評等與交易業務誘因；賣方平均目標價與家數未找到"])
rcrow("c2", "FY2028 營收與利潤共識", [f"=PL!J{Bm['rev']}", None, "未找到", "—", "FY2028 共識未找到"])
rch("h3", "3. 同業與日期（G2-6、G2-10）")
rcrow("p1", "（對照列）同業 P/S 中位／本公司現行 P/S ÷ 中位", [f"=Val!C{VR['ps_medrow']}", None, f"=Val!C{VR['ps_ratio']}", "資料商 TTM", "同業價格日 " + _PSQ + "（8 家同日，逾期 0 家；逐家標價格日見 Val 頁）；同業前瞻 P/E 未找到，只用 P/S；歷史相對倍數 rm_adj（Derived）調整"])
RC.cell(r + 1, 1, '="同業逾期 "&Val!C%d&" 家（價格日與現價日相差超過 2 個交易日）；10 年期公債殖利率資料日 "&TEXT(rf_date,"yyyy-mm-dd")&IF(ABS(NETWORKDAYS(rf_date,px_date))-1>2,"（逾期）","")&"；現價日 "&TEXT(px_date,"yyyy-mm-dd")&"；資產負債表日 "&TEXT(val_date,"yyyy-mm-dd")&"（3Q26，資料商季表與公司 IR 簡報互證）。"' % VR["ps_old"])
RC.cell(r + 2, 1, "4. 口徑（G6）：Comparable 主腿為 P/S＝同業中位 P/S × rel_mult × 本公司目標時點 TTM 營收 ÷ 股數，與 PS／PSG 相對值同口徑；rel_mult 只用 PS 讀數 %.4f（PSG 有效點 %d < 12，讀數 %.4f 只作參考）；Sens 缺 psg_only 一案。" % (_G["geo_base"], _RM["valid_points"]["psg"], _G["psg_reading_ref_only"]))
RC.cell(r + 3, 1, "5. 關係人營收集中度：三星集團關係人營收占合併營收 81.6%（FY2025；FY2024 80.3%；Derived，媒體轉引 DART，第二來源，DART 原文未讀取），個別報表口徑 84.17%、三星電子單一客戶 42.8%。銷量與價格由集團決定，不另設假設；價格保留率區間（In 頁 ret_A／B／C）已用較低的保留率反映客戶議價力，但無證據可分出集團內外價差（分不出來）。")
RC.cell(r + 4, 1, "6. 股數與可轉債：流通股 77.35 百萬股（資料商申報日股數，封面未取得）；KKR 可轉債面額 1,220.0 十億、轉換價 180,000、轉換股 6.778 百萬股；DCF 腿價內（現價高於轉換價 180,000）採 if-converted：股數加轉換股、債務不計（不重複計），不價內則扣面額；Comparable P/S 主腿（股權口徑）不扣面額，轉換檢定只決定股數：每股價值 > 轉換價用含轉換股的股數，否則用 77.35 百萬股；兩腿各以同一檢定判定。Sens 有「不轉換」（conv_on＝0）與「一律轉換」（conv_on＝2）兩案。庫藏股 27,614 股；母公司沒有股票酬勞計畫（2026 年第 3 季檢閱報告書附註 19、30）。")
RC.cell(r + 5, 1, "7. 淨債務口徑：現金 2,115.3＋短期金融商品 5,164.6（2026-09-30；6-30 為 1,556.5＋6,078.9）全額計入（短期金融商品比例有 Sens）；無其他有息借款（長期借款與公司債帳面 1,097.6 推定即可轉債負債成分，未轉換時改以面額計）；租賃負債 744.4 不計入，租賃本金償還已自折舊攤銷加回中扣除；高案另加全額租賃負債。長期金融商品 452.9 全是股權投資與關聯企業，v0.5 起全額加回，另加投資性不動產 34.3、扣質押定存 10.0。")
RC.cell(r + 6, 1, "8. 未找到：見 data/research_samsungsds.md 第 9 節與 README「未找到／未查」（年報全文、員工數與利用率、FabriX／Brity 營收與 token 量、同業前瞻 P/E、1Q26 分部營業利益、賣方平均目標價）。")
RCR["sbc_h"] = r + 8
RC.cell(r + 8, 1, "9. DCF（股票薪酬加回）對照：只作對照，不進加權目標價；股票薪酬只有子公司的 0.5 十億韓元（前三季），sbc_r 以 0 計，讀數等於主 DCF；填入 SBC 占營收即時加回（稅後，含終值）").font = BOLD
for j, h in enumerate(["情境 A", "情境 B", "情境 C", "情境加權"], 2): RC.cell(r + 9, j, h).font = BOLD
RC.cell(r + 9, 1, "項目")
_rows = ["SBC 占營收（In 頁 sbc_r；只作對照，不進模型）", "加回現值（十億韓元）", "DCF（股票薪酬加回）每股價值（評價日，韓元）", "DCF（股票薪酬加回）目標價（目標時點，韓元）", "主 DCF 目標價（對照，韓元）", "差額：加回 − 主 DCF（韓元）"]
RCR["sbc_a"] = r + 10
for i_, lab_ in enumerate(_rows): RC.cell(r + 10 + i_, 1, lab_)
for j_, X_ in enumerate("ABC"):
    col = "BCD"[j_]; fr_ = FC_[X_]
    pv_terms = "+".join(f"Val!{c}{fr_['rev']}/(1+Val!$B${VR['wacc']})^Val!{c}{fr_['t']}" for c in "GIJKLMN")
    RC[f"{col}{r+10}"] = "=sbc_r"; RC[f"{col}{r+10}"].number_format = "0.0%"
    RC[f"{col}{r+11}"] = f"=sbc_r*(1-tax)*({pv_terms}+Val!N{fr_['rev']}*(1+Val!$B${VR['g']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})/(1+Val!$B${VR['wacc']})^Val!O{fr_['t']})"
    RC[f"{col}{r+12}"] = f"=(Val!B{fr_['eq']}+{col}{r+11})*1000/Val!B{fr_['shd']}"
    RC[f"{col}{r+13}"] = f"=MAX(0,{col}{r+12}*(1+Val!$B${VR['ke']})^Val!$B${VR['tau']}-Val!$B${VR['dps_t']})"
    RC[f"{col}{r+14}"] = f"=Val!B{fr_['vt']}"
    RC[f"{col}{r+15}"] = f"={col}{r+13}-{col}{r+14}"
    for k_, f_ in zip(range(1, 6), ["#,##0.0", "#,##0.00", "#,##0.00", "#,##0.00", "#,##0.00"]): RC[f"{col}{r+10+k_}"].number_format = f_
for k_ in (3, 4, 5):
    RC[f"E{r+10+k_}"] = f"=tp_wA*B{r+10+k_}+tp_wB*C{r+10+k_}+tp_wC*D{r+10+k_}"; RC[f"E{r+10+k_}"].number_format = "#,##0.00"
RCR["sbc_n"] = 6
RCR["dom_h"] = r + 17
RC.cell(r + 17, 1, "10. 主導變數反解：使加權目標價＝現價所需的值（整本重算割線法；原則第 4 條；不是評等門檻）").font = BOLD
for j, h in enumerate(["基準值", "反解值", "單位", "說明"], 2): RC.cell(r + 18, j, h).font = BOLD
KREQ = json.load(open(A.kreq, encoding="utf-8")) if A.kreq and os.path.exists(A.kreq) else None
for i_, row_ in enumerate(KREQ["rows"] if KREQ else []):
    RC.cell(r + 19 + i_, 1, row_["label"])
    for j, v in enumerate([row_["base"], row_["solved"], row_["unit"], row_["note"]], 2): RC.cell(r + 19 + i_, j, v)
RCR["kreq_a"] = r + 19; RCR["kreq_n"] = len(KREQ["rows"]) if KREQ else 0
FP = hashlib.sha256((BUILD_ID + json.dumps([(k, str(IN.cell(rr, 5).value)) for k, rr in sorted(IN_ROW.items())], ensure_ascii=False)).encode()).hexdigest()[:12]
BUILD_ID = f"samsungsds-{VER}-{FP}"
if KREQ: RC.cell(r + 19 + RCR["kreq_n"], 1, "反解結果對應輸入指紋 " + str(KREQ["fingerprint"]) + "；" + ("與本檔一致" if KREQ["fingerprint"] == FP else "與本檔不一致（過期，須重跑）"))
# ===================================== Sens
SE["A1"] = "Sens — 敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列與情境權重不列（三情境本身就是情境分析）。"
SE["A2"] = "token 價格層級與額外推論倍數的「高」案只動成本一邊，標「上界」；另列價格與成本聯動、模型組合（路由到便宜模型）案例（原則第 44 條）。rel_mult 缺 psg_only 一案（PSG 有效點 7 < 12）；ps_only 與基準同值（基準即只用 PS）。"
SE.cell(3, 1, "build_id"); SE.cell(3, 4, BUILD_ID)
SE.cell(4, 1, "模型狀態"); SE.cell(4, 4, "CURRENT" if (SENS and SENS.get("fingerprint") == FP) else "STALE")
SE.cell(5, 1, "基準加權目標價（本檔）"); SE.cell(5, 4, f"=Val!B{VR['tp']}")
SE.cell(6, 1, "敏感度重算時的基準加權目標價"); SE.cell(6, 4, SENS["base_tp"] if SENS else None)
SE.cell(7, 1, "敏感度重算時的輸入指紋"); SE.cell(7, 4, SENS["fingerprint"] if SENS else None)
HDR_R = 9
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（韓元）", "投資建議"], 1): SE.cell(HDR_R, j, h).font = BOLD
SE_ROWS = []
if SENS:
    rr = HDR_R + 1
    for case in SENS["cases"]:
        SE.cell(rr, 1, case["label"]); SE.cell(rr, 2, case["setting"]); SE.cell(rr, 3, case["side"]); SE.cell(rr, 4, case["tp"]); SE.cell(rr, 5, f"=D{rr}/$D$5-1")
        SE.cell(rr, 6, case["key"]); SE.cell(rr, 7, case["dcf"]); SE.cell(rr, 8, f"=G{rr}-Val!$B${VR['tpdcf']}"); SE.cell(rr, 9, case["rec"]); SE_ROWS.append(rr); rr += 1
    SE.cell(rr + 1, 1, "註：tp_wA／B／C（情境權重）與 auto／ret／proj／dcreal 各情境列不列：三情境並列已涵蓋。psg_only 案不適用：PSG 有效點不足。")
SE_END = HDR_R + len(SE_ROWS)
# ===================================== Sources
SO["A1"] = "來源與版本"; SO.cell(2, 1, "項目"); SO.cell(2, 2, "內容")
for i, (a, b2) in enumerate([("Tokenomics 快照", f"{TK_VER}（data/tokenomics_snapshot_v22.6.json）；名稱：IF_TaskLen、IF_TaskTokFresh／Cached／Dec、IF_Price{{Fresh,Cached,Out}}_{{Terra,Sol,Astra}}、IF_TaskSucc_{{Terra,Sol,Astra}}"),
                              ("研究包", "software_ai/samsungsds/data/research_samsungsds.md、facts_samsungsds.csv、segments.json"),
                              ("公司申報", "Samsung SDS 各季與年度業績新聞稿（samsungsds.com，2022-01 至 2026-10-30）、韓國財經媒體法說報導（ZDNet Korea、머니투데이방송、inews24）、StockAnalysis（S&P Global）財報；DART、KIND 本環境無法讀取，未逐格核對；WebFetch 摘要模型轉錄（非逐字人工核對）"),
                              ("同業倍數", "software_ai/data/relmult_hist/out/" + PPF + "（NRI、Fujitsu、NEC、TIS、BIPROGY、ACN、CTSH、INFY；價格日 " + _PSQ + "；股數與 TTM 營收見 data/px/peer_fundamentals_" + PX.DATE + ".csv；Derived）"),
                              ("市場參數", "software_ai/data/px/" + PXF + "（SAMSUNGSDS 收盤 " + PXS + "、FX_USDKRW）；software_ai/data/" + MPF + "（韓國 10 年期國債 rf " + RFD.isoformat() + "）；歷史相對倍數：software_ai/data/relmult_hist/out/samsungsds.json（方法 " + RM_METHOD + "）"),
                              ("本版先驗", "未做")], 3):
    SO.cell(i, 1, a); SO.cell(i, 2, b2)
# ===================================== README（公式組字；字串常值每段 ≤ 240 字元）
RD["A1"] = FM("Samsung SDS（018260）個股模型 " + VER + "｜資料截止 ", X('TEXT(data_date,"yyyy-mm-dd")'), "｜成品日 " + VDATE + "｜股價基準日 ", X('TEXT(px_date,"yyyy-mm-dd")'), "｜build_id " + BUILD_ID + "｜本版未做先驗")
RD["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。"
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
EB = SC["B"]
tx = lambda e, f: X(f'TEXT({e},"{f}")')
RD["A3"] = FM("命題：AI 進入 IT 服務後，SI＋ITO 的人力計價營收＝AI 新專案增量 − 價格侵蝕（客戶分享生產力）− 推論成本，利潤再加省下的人力成本；雲端另以 AI 資料中心容量 × 每 MW 年營收驅動。情境 B 在 FY2032 的 AI 淨效果（營收口徑，含資料中心增量）為 ",
              tx(f"Thesis!N{EB['net']}", "0.0"), " 十億韓元（AI 新專案 ", tx(f"Thesis!N{EB['prj']}", "0.0"), " ＋ AI 資料中心 ", tx(f"Thesis!N{EB['dcr']}", "0.0"), " − 價格侵蝕 ", tx(f"Thesis!N{EB['ero']}", "0.0"), " − 推論成本 ", tx(f"Thesis!N{EB['inf']}", "0.00"),
              "），SI＋ITO 營業利益效果 ", tx(f"Thesis!N{EB['aiop']}", "0.0"), " 十億韓元；損益兩平所需價格保留率 ", tx(f"Thesis!N{EB['be']}", "0%"), "（基準 ", tx("ret_B", "0%"), "）。")
RD["A4"] = FM("命題的可證偽指標：IT Services 分部營業利益率（最近兩季 ", tx("mg_it", "0.0%"), "）、SI＋ITO 營收年增（9M26 −3.3%）、Cloud 年增與 AI 資料中心容量（公司目標 2029 年 230 MW）、關係人營收占比（FY2025 81.6%，媒體轉引 DART）；任何一項偏離基準區間即須重估。")
RD["A5"] = FM("投資建議（在價格保留率落在情境 A 到 C 區間、推論成本取 Tokenomics 市場價且不降價的基準假設下）：", X(VB("rec")), "；估值評等 ", X(VB("tier")), "；加權目標價 ", tx(VB("tp"), "0.00"), " 韓元，上檔空間 ", tx(VB("up"), "+0.0%;-0.0%"), "（現價 ", tx("px", "0"), " 韓元，", tx("px_date", "yyyy-mm-dd"),
              "）；收支關卡（FY2027–FY2031 自由現金流扣股利合計，情境 B）", tx(VB("gate"), "0.0"), " 十億韓元")
RD["A6"] = FM("二、DCF 目標價 ", tx(VB("tpdcf"), "0.00"), "、Comparable 目標價 ", tx(VB("tpcomp"), "0.00"), " 韓元；落差 ", tx(VB("gap_dcf_cmp"), "0"), " 韓元；DCF 隱含 P/S ", tx(VB("impl_ps"), "0.00"), " 倍對主腿有效 P/S ", tx(VB("ps_eff"), "0.00"), " 倍（同業中位 ", tx("ps_med", "0.00"), " × rel_mult ", tx("rm_adj", "0.00"),
              "），倍數差貢獻 ", tx(VB("gap_pe"), "0"), " 韓元；落差主因是 P/S 主腿為股權口徑、不計淨現金（約占市值一半），DCF 計入；其餘來自折現率、終值、時點（DCF 自評價日、Comparable 為目標時點）；股票薪酬可忽略。")
RD["A7"] = FM("三、情境 B FY2027 營收 ", tx(f"Recon!B{RCR['rev27']}", "0.0"), " 十億韓元（無營收指引）；營業利益 ", tx(f"Recon!B{RCR['oi27']}", "0.0"), "，公司口頭目標 ", tx(f"Recon!C{RCR['oi27']}", "0.0"), " 以上（Interested-party，2026-10-29）、LS 證券 ", tx(f"Recon!D{RCR['oi27']}", "0.0"), "；本模型與目標差 ", tx(f"Recon!B{RCR['gap']}", "0.0"), " 十億韓元。")
RD["A8"] = FM("推論成本：每任務推論成本（Tokenomics 市場價，Analogy）約 ", tx(f"Thesis!C{TKR['task']}", "0"), " 韓元，情境 B FY2032 推論成本僅 ", tx(f"Thesis!N{EB['inf']}", "0.00"), " 十億韓元；Samsung SDS 未揭露 token 量與代理任務量，每任務 token 取 Tokenomics 2 小時任務值（Analogy），額外倍數為 Assumed。")
RD["A9"] = FM("四、現價隱含 FY2032 營業利益率 ", tx(f"RevDCF!B{RVR['m1']}", "0.0%"), "（情境 B 為 ", tx(f"RevDCF!B{RVR['m0']}", "0.0%"), "）；永續價值占 EV 約 ", tx(f"Val!B{FC_['B']['tvs']}", "0%"), "。")
_xb = []
if SENS:
    _cs = {(c["key"], c["side"]): SE_ROWS[i] for i, c in enumerate(SENS["cases"])}
    _r1, _r2 = _cs[("sti_k", "低")], _cs[("rm_adj", "低")]
    _xb = ["　Sens 跨級案例：sti_k 低案加權目標價 ", tx(f"Sens!D{_r1}", "#,##0"), "（上檔 ", tx(f"Sens!D{_r1}/px-1", "+0.0%;-0.0%"), "，評等 ", X(f"Sens!I{_r1}"), "）；rm_adj 低案加權目標價 ", tx(f"Sens!D{_r2}", "#,##0"), "（上檔 ", tx(f"Sens!D{_r2}/px-1", "+0.0%;-0.0%"), "，評等 ", X(f"Sens!I{_r2}"), "）；其餘 Sens 案評等同基準。"]
RD["A10"] = FM("五、上檔空間 ", tx(VB("up"), "+0.0%;-0.0%"), "（DCF ", tx(VB("upd"), "+0.0%;-0.0%"), "、Comparable ", tx(VB("upc"), "+0.0%;-0.0%"), "）；Comparable 主腿為 P/S 口徑（同業中位 P/S ", tx("ps_med", "0.00"), "，價格日目標 ", tx("ps_q", "yyyy-mm-dd"), "、逾期 ", X(f'COUNTIF(Val!F{PS_A}:F{PS_B},"逾期")'),
               " 家；× rel_mult ", tx("rm_adj", "0.00"), "（只用歷史 PS 相對值，Derived；PSG 有效點不足 12，讀數 ", tx("psg_ref", "0.00"), " 只作參考）× 目標時點 TTM 營收 ÷ 股數），與 PS／PSG 相對值同口徑；本公司現行 P/S 為同業中位的 ", tx(VB("ps_ratio", "C"), "0.00"), " 倍；可轉債：P/S 主腿不扣面額，轉換檢定只決定股數（每股價值 > 轉換價才含轉換股）；DCF 腿情境 B 稀釋股數 ", tx(f"Val!B{FC_['B']['shd']}", "0.000"), " 百萬股。")
RD["A11"] = FM("合理性關卡（G3，發布前）：DCF 目標價 ÷ 現價 ", tx(VB("tpdcf") + "/px", "0.00"), "（界線 0.25 至 4）；EV（情境 B）", tx(f"Val!B{FC_['B']['ev']}", "0"), " 十億韓元", X(f'IF(Val!B{FC_["B"]["ev"]}<0,"（為負）","（為正）")'), "；評等 ", X(VB("tier")), "；FY2027 營收指引未找到，營業利益對公司口頭目標差 ", tx(f"Recon!B{RCR['oi27']}/Recon!C{RCR['oi27']}-1", "+0.0%;-0.0%"), "；",
               X(f'IF(OR({VB("tpdcf")}/px<0.25,{VB("tpdcf")}/px>4,Val!B{FC_["B"]["ev"]}<0,{VB("tier")}="強力買進",{VB("tier")}="強力放空",ABS(Recon!B{RCR["oi27"]}/Recon!C{RCR["oi27"]}-1)>0.1),"有項目觸發，須診斷後才可發布（診斷見 README 檔「G3 合理性關卡」）。","皆未觸發，無須另行診斷。")'),
               " 費用率證據（G3-1）：營業利益率 FY2023A ", tx(f"PL!C{PR['B']['opm']}", "0.0%"), "、FY2024A ", tx(f"PL!D{PR['B']['opm']}", "0.0%"), "、FY2025A ", tx(f"PL!E{PR['B']['opm']}", "0.0%"), "（FY2026E 含 1Q26 一次性退休給付準備金 112.0）；分部利益率基準持平於最近兩季實績（已獲利），規模經濟不足以拆固定與變動成本，上行由 Sens 低高區間涵蓋。")
RD["A12"] = "v1.3 展示層"
RD["A13"] = FM("Samsung SDS：", X(VB("rec")), "，加權目標價 ", tx(VB("tp"), "0.00"), " 韓元（上檔 ", tx(VB("up"), "+0.0%;-0.0%"), "）；本版未做先驗。")
RD["A14"] = "本版要點"
RD["A15"] = "官方營收分部＝IT Services、Logistics（K-IFRS 8；曆年制）；Cloud 為 IT Services 內公司固定揭露的次產品線，另列用量驅動；歷史最近季到 3Q26，資產負債表 2026-09-30（v0.3 滾入；資料商季表與公司 IR 簡報互證，並以 2026-11-17 檢閱報告書核對主要餘額）。"
RD["A16"] = "命題以交付人員恆等式驅動 SI＋ITO（IT Services 不含 Cloud）；Cloud 基線以成長路徑，AI 資料中心增量以容量 × 每 MW 營收 × 實現率；Logistics 為貨量×運價的轉手營收，不套原型 L。"
RD["A17"] = "推論成本只讀 Tokenomics v22.6 快照；Samsung SDS 無 token 或代理任務量揭露，每任務 token 與價格層級為 Analogy，額外倍數為 Assumed，待 AI供應鏈登錄。三星關係人營收占 81.6%（媒體轉引 DART，第二來源），寫入 Recon，不另設假設。"
RD["A18"] = "未做事項：先驗；三層基準協調、Wattonomics 對照不適用；員工數與利用率、同業前瞻 P/E、1Q26 分部營業利益：未找到。"
RD["A19"] = FM("DCF（股票薪酬加回）對照：目標價 ", tx(f"Recon!E{RCR['sbc_a']+3}", "0.00"), " 韓元（主 DCF ", tx(f"Recon!E{RCR['sbc_a']+4}", "0.00"), " 韓元，差額 ", tx(f"Recon!E{RCR['sbc_a']+3}-Recon!E{RCR['sbc_a']+4}", "0.00"), " 韓元）；股票薪酬占營收 ", tx("sbc_r", "0.0%"), "（前三季只有子公司的 0.5 十億韓元），只作對照，不進加權目標價。",
               X('IF(' + VB("up") + '>=-0.25,"　評等邊界：基準上檔 "&TEXT(' + VB("up") + ',"+0.0%;-0.0%")&"，距「放空」界線（−25%）"&TEXT((' + VB("up") + '+0.25)*100,"0.0")&" 個百分點。","")'),
                              *_xb)
RD["A20"] = "市場資料日期"
RD["A21"] = FM("現價 ", tx("px_date", "yyyy-mm-dd"), " 收盤", X('IF(NETWORKDAYS(px_date,work_date)-1>2,"（距工作日 "&TEXT(work_date,"yyyy-mm-dd")&" 逾 2 個交易日：逾期）","")'), "；無風險利率資料日 ", tx("rf_date", "yyyy-mm-dd"), X('IF(ABS(NETWORKDAYS(rf_date,px_date))-1>2,"（逾期）","（與現價日相差不逾 2 個交易日）")'), "；同業 P/S 價格日目標 ", tx("ps_q", "yyyy-mm-dd"), "，逾期 ",
               X(f'COUNTIF(Val!F{PS_A}:F{PS_B},"逾期")'), " 家；同業價格日 ", X(f'TEXT(MIN(Val!E{PS_A}:E{PS_B}),"yyyy-mm-dd")'), " 至 ", X(f'TEXT(MAX(Val!E{PS_A}:E{PS_B}),"yyyy-mm-dd")'), "；資產負債表與股數 ", tx("val_date", "yyyy-mm-dd"), "（3Q26 季底；資料商季表與公司 IR 簡報互證）。")
RD["A22"] = FM("主要失效條件（可觀察）：IT Services 分部營業利益率跌破 ", tx("mg_it-0.015", "0.0%"), "；SI＋ITO 營收年增低於 −6%；AI 資料中心容量路徑（2029 年 230 MW）落後；價格保留率實際低於損益兩平 ", tx(f"Thesis!N{EB['be']}", "0%"), "；關係人營收占比續升而價格保留低於情境 C 的 ", tx("ret_C", "0%"), "。")
RD["A23"] = "風險登錄"
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"], 1): RD.cell(24, j, h)
for i, rk in enumerate([("客戶要求分享 AI 生產力（價格保留率下降）", "是", "ret 三情境（關係人客戶議價力強）", "IT Services 營收與營業利益年增差"), ("自動化取代工時", "是", "auto 三情境", "SI＋ITO 營收、交付人員數（未揭露）"), ("推論成本侵蝕", "是", "Tokenomics 市場價與倍數", "推論成本占營收"),
                        ("AI 資料中心容量實現與出資結構", "是", "dcreal 三情境、own_sh、cx_mw、mg_dc 區間", "容量（MW）、DBO 合約、資本支出"), ("可轉債 6.78 百萬股稀釋", "是", "if-converted 價內檢定", "股價 vs 轉換價 180,000")], 25):
    for j, v in enumerate(rk, 1): RD.cell(i, j, v)
RD.cell(31, 1, "工作表：README、In、Hist、Q、Thesis、PL、CF、Val、RevDCF、Recon、Sens、Sources")
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"], 1): RD.cell(33, j, h)
for i, rk in enumerate([("Thesis", "util、hrs_y、rate0、c_head、sav_r、auto／ret／proj／dcreal_A／B／C、inf_mult、tk_tier、rev_mw、mg_dc、cx_mw、own_sh", "隱含人數、AI 淨效果、損益兩平價格保留率、推論成本、AI 資料中心營收與資本支出", "人數 × 利用率 × 工時 × 單價 → 營收；侵蝕、新專案、推論成本 → 淨效果；容量 × 每 MW 營收 → 雲端增量"),
                        ("PL", "gv_27／32、gc_27／32、gl_27／32、mg_it、mg_lg、tax、fin_net", "分部營收、營業利益、淨利、EPS", "分部營收 × 利益率 ＋ AI 效果 → 營業利益 → 淨利"),
                        ("Val", "rf、beta_raw、erp、g_tv、w_dcf、ps_med、rm_adj、conv_on", "WACC、DCF、Comparable、加權目標價、評等", "FCFF 折現＋同業 P/S × 相對倍數 × TTM 營收 → 加權；可轉債 if-converted"),
                        ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")], 34):
    for j, v in enumerate(rk, 1): RD.cell(i, j, v)
RD["A41"] = (f'="一、最弱的輸入是相對倍數 "&TEXT(rm_adj,"0.00")&"（三星 SDS 的 P/S 對同業中位的五年中位）。看空靠倍數回落，不靠獲利變差：情境 B 的營業利益到 FY2032 仍成長。評等分界在 "&TEXT({VB("rm_flip")},"0.00")&"；2026 年 6 月底單季為 "&TEXT({VB("alt_last","E")},"0.00")&"，用它算加權 "&TEXT({VB("alt_last")},"#,##0")&" 韓元、"&{VB("alt_last","D")}&"；用現行相對值算為"&{VB("alt_now","D")}&"。"')
RD["A39"] = ("版本沿革：v0.5（2026-12-29）Gemini 稽核第 32 批修正：長期金融商品 452.9 十億韓元查明全是股權投資與關聯企業，由不加回改為全額加回，另加投資性不動產 34.3、扣質押定存 10.0；Tokenomics 快照升 v22.6（只影響最高價層級的對照）。v0.4（2026-12-24）目標價檢查修正：相對倍數更正（同業富士通歷史資料）、雲端 FY2027 年增改用公司前三季實績 13.7%、同業比較不再扣非控制權益、DCF 扣租賃利息、新增評等對照列。v0.3（2026-12-19）滾入 3Q26：評價日 2026-06-30 → 2026-09-30（現金、短期與長期金融商品、非控制權益、租賃改 9-30 值），DCF 2H26E 欄扣 3Q26 已實現 FCFF；3Q26 歸屬母公司淨利補入；預測輸入不改。"
             "v0.2（2026-12-03）依 G14：現價、匯率、rf、同業 P/S、歷史相對倍數改讀全批統一資料檔（價格日 2026-12-02；相對倍數方法 v2，Samsung SDS 讀數不變）；"
             "終值折現量測為 FY2032 年底（評價日起 6.504 年，與評價日至 FY2032 年底的 6.510 年僅差閏日 0.006 年），不修改；3Q26 DART 分기보고서與公司 IR 財務資料原文本環境未能讀取，損益與資產負債表不滾入（仍為 2026-06-30）。"
             "v0.1（2026-11-29）首版（第二批個股模型，G11）；本版未做先驗。")
# ===================================== 套用 In 版面、樣式與輸出
import apply_in_layout
apply_in_layout.apply(wb, VER, VDATE)
for name, rng in (("PL_hdr", f"PL!$C${PR['B']['hdr']}:$N${PR['B']['hdr']}"),): wb.defined_names[name] = DefinedName(name, attr_text=rng)
# G11 第 8 條：具名範圍不得像儲存格位址；公式字串常值 ≤ 255
_addr = re.compile(r"^[A-Za-z]{1,3}[0-9]+$"); _rc = re.compile(r"^[RrCc][0-9]+", re.I)
bad = [n for n in wb.defined_names if _addr.match(n) or re.match(r"^[RC][0-9]", n, re.I)]
assert not bad, bad
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                for m in re.finditer(r'"((?:[^"]|"")*)"', c.value): assert len(m.group(1)) <= 255, (ws.title, c.coordinate, len(m.group(1)))
wb.save(A.out)
rowmap = {"IR": IN_ROW, "TR": TR, "SC": SC, "PR": {k: v for k, v in PR.items() if k != "IS"}, "IS": PR["IS"], "VR": VR, "FC": FC_, "RVR": RVR, "RCR": RCR, "CR": CR, "TKR": TKR, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "HDR_R": HDR_R, "BUILD_ID": BUILD_ID, "FP": FP, "GATE": GATE, "HR": HR, "PS": [PS_A, PS_B], "Q4": Q4}
if os.environ.get("ROWMAP"): json.dump(rowmap, open(os.environ["ROWMAP"], "w"), ensure_ascii=False, indent=1, default=str)
print("built", A.out, BUILD_ID)
