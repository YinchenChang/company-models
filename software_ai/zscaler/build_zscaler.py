#!/usr/bin/env python3
"""Zscaler（ZS）個股模型 v0.2（v0.1＋G13b：延伸期 FY2033–FY2037 與股票薪酬占營收收斂）：命題（原型 P 按防護範圍計價）＋營收線 → 損益表 → FCFF DCF／同業 P/S。
用法：python3 software_ai/zscaler/build_zscaler.py [--no-sens]
  1. 建基準檔並以 LibreOffice 重算；2. 逐案整本重算（Sens）；3. 寫成品 dist/<日期>_Zscaler個股模型_v0.2.xlsx 並重算。
需要：python3＋openpyxl、LibreOffice（soffice）。暫存檔在 /home/claude/scratch/zscaler（不存在則用系統暫存資料夾）。
樣板：software_ai/paloalto/build_paloalto.py（v0.2.2）；本檔沿用其工作表結構與列標籤。"""
import copy, datetime, glob, hashlib, json, math, os, re, shutil, subprocess, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as CL
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
SCR = os.environ.get("ZS_SCRATCH") or ("/home/claude/scratch/zscaler" if os.path.isdir("/home/claude/scratch") else os.path.join(__import__("tempfile").gettempdir(), "scratch", "zscaler"))
VER, VDATE = "0.4", "20261224"
# 市場輸入（現價、rf、同業 P/S、CrowdStrike 收盤與目標價）一律在建置時讀共用資料檔，不寫死（工作單 G14 第 1 節）
import csv, importlib.util
_px_spec = importlib.util.spec_from_file_location("swai_px", os.path.join(ROOT, "software_ai", "data", "tools", "px.py"))
PX = importlib.util.module_from_spec(_px_spec); _px_spec.loader.exec_module(PX)
# 影響拆解用（工作單 G14 第 3 節；只算基準檔，不寫 dist）：ZS_MKT=old（前一版市場輸入：2026-11-27 現價、rf、同業 P/S）、ZS_TV=mid（前一版終值期中折現）、ZS_SBC=recon（前一版股票薪酬口徑：調節表含雇主薪資稅）、ZS_Q1=0（不滾入 FY2027 Q1）
_mk = os.environ.get("ZS_MKT", "new")   # new｜old｜px+rf+ps 的子集（以 + 連接；只算基準檔，拆解用）
PARTS = {"px", "rf", "ps"} if _mk == "new" else (set() if _mk == "old" else set(_mk.split("+")))
MKT_OLD = not PARTS
TV_MID = os.environ.get("ZS_TV", "end") == "mid"
SBC_RECON = os.environ.get("ZS_SBC", "cfs") == "recon"
Q1ON = os.environ.get("ZS_Q1", "1") == "1"
PTN = "" if SBC_RECON else "-[ptxx]"   # 雇主薪資稅（現金支出）從 GAAP EBIT 扣除；前一版調節表口徑已含於股票薪酬
OVJ = json.loads(os.environ.get("ZS_OV") or "{}")   # 量測用：覆寫 In 頁基準值（只算基準檔）
STEP = _mk != "new" or TV_MID or SBC_RECON or not Q1ON or bool(OVJ) or os.environ.get("ZS_STEP") == "1"
MKTJ = json.load(open(os.path.join(ROOT, "software_ai", "data", "batch2_market_params.json"), encoding="utf-8"))
if "px" in PARTS:
    _pc = PX.close("ZS"); PXD, PXCL = _pc["date"], _pc["close"]
else:
    PXD, PXCL = "2026-11-27", 239.49
if "rf" in PARTS:
    _rf = PX.rf("US"); RFV, RFD, RFSRC = _rf["value"], _rf["date"], _rf["source"]
else:
    RFU = MKTJ["rf"]["US"]; RFV, RFD, RFSRC = RFU["value"], "2026-11-25", RFU["source"]
if "ps" in PARTS:
    PSFILE = "peer_ps_%s_zscaler.json" % PX.DATE
    _pr = {r["代號"]: r for r in csv.DictReader(open(os.path.join(ROOT, "software_ai", "data", "relmult_hist", "peer_ps.d", PX.DATE, "zscaler.csv"), encoding="utf-8-sig"))}
    PS_DATE = {k: _pr[k]["價格日"] for k in ("PANW", "CRWD", "FTNT", "CHKP", "NET", "OKTA", "S")}
else:
    PSFILE = "peer_ps_20261127_zscaler.json"
    PS_DATE = {"PANW": "2026-11-24", "CRWD": "2026-11-27", "FTNT": "2026-11-27", "CHKP": "2026-11-27", "NET": "2026-11-27", "OKTA": "2026-11-25", "S": "2026-11-06"}
if MKT_OLD:
    CRWD_CL, CRWD_TP = 217.20, 61.4552327313079
    CRWD_FILE, CRWD_PX_AT, CRWD_UP = "20261124_CrowdStrike個股模型_v0.2.2.xlsx", 226.61, -0.729
else:
    CRWD_CL = PX.close("CRWD")["close"]
    # CrowdStrike 現行成品（software_ai/crowdstrike/dist/ 內唯一的現行 xlsx）Val 頁「目標價（DCF 與 Comparable 加權）」；建置時讀，不寫死
    _cf = [f for f in sorted(glob.glob(os.path.join(ROOT, "software_ai", "crowdstrike", "dist", "*CrowdStrike個股模型_v*.xlsx")))]
    if len(_cf) != 1: raise SystemExit(f"software_ai/crowdstrike/dist/ 應只有一個現行成品 xlsx，實際 {_cf}")
    CRWD_FILE = os.path.basename(_cf[0])
    _cw = openpyxl.load_workbook(_cf[0], data_only=True)["Val"]
    _hit = [r for r in range(1, _cw.max_row + 1) if str(_cw.cell(r, 1).value or "").startswith("目標價（DCF 與 Comparable 加權）")]
    if len(_hit) != 1 or not isinstance(_cw.cell(_hit[0], 2).value, (int, float)): raise SystemExit("CrowdStrike 成品 Val 頁找不到唯一的「目標價（DCF 與 Comparable 加權）」數值列")
    CRWD_TP = float(_cw.cell(_hit[0], 2).value)
    CRWD_PX_AT = float(next(_cw.cell(r, 2).value for r in range(1, _cw.max_row + 1) if str(_cw.cell(r, 1).value or "").startswith("現價（")))
    CRWD_UP = float(next(_cw.cell(r, 2).value for r in range(1, _cw.max_row + 1) if str(_cw.cell(r, 1).value or "").startswith("上檔空間：加權目標價")))
RELJ = json.load(open(os.path.join(ROOT, "software_ai", "data", "relmult_hist", "out", "zscaler.json"), encoding="utf-8"))
RELG = RELJ["groups"]["all"] if "groups" in RELJ else RELJ
PSJ = json.load(open(os.path.join(ROOT, "software_ai", "data", "relmult_hist", "out", PSFILE), encoding="utf-8"))
PSG = PSJ["companies"]["zscaler"]["groups"]["all"]
# v0.4：同業中位剛好落在哪一家會左右結果，故並列其他同業組合；每種組合用同一支共用程式、同一批歷史資料重算自己的相對倍數。只讀共用庫，不寫檔。
def _alt_peers():
    import importlib.util, statistics
    sp = importlib.util.spec_from_file_location("swai_rmh", os.path.join(ROOT, "software_ai", "data", "tools", "relmult_hist.py"))
    rm = importlib.util.module_from_spec(sp); sp.loader.exec_module(rm); rm.write_csv = lambda R: None
    P7 = ["PANW", "CRWD", "FTNT", "CHKP", "NET", "OKTA", "S"]
    sets = [("p4", "Fortinet 模型那組換成 ZS 看的 4 家（PANW、CRWD、FTNT、CHKP）", P7[:4]), ("xCRWD", "7 家拿掉 CRWD（併購買方）", [q for q in P7 if q != "CRWD"]), ("xFTNT", "7 家拿掉 FTNT", [q for q in P7 if q != "FTNT"])]
    res = rm.analyse("zscaler_alt", "ZS", {"all": P7, **{k: q for k, _, q in sets}})[0]
    if abs(res["groups"]["all"]["geo_base"] - RELG["geo_base"]) > 1e-9: raise SystemExit("共用庫重算的 7 家係數與 out/zscaler.json 不同")
    res["groups"]["all"] = _org(res["groups"]["all"], rm)
    out = []
    for k, lab, q in sets:
        g = _org(res["groups"][k], rm); st = g["ps_stats"]
        out.append(dict(key=k, label=lab, peers=q, ps_med=statistics.median([PSG["peers"][x] for x in q]), geo=g["geo_base"], rel=min(max(g["geo_base"], st["min"]), st["max"]), lo=st["min"], hi=st["max"]))
    return out, res["groups"]["all"]
# 2026-12-24（獨立挑戰後；規格第 5 節第 4 條）：成長比兩邊都剔除併購。本公司用不含 Red Canary 的 ARR 年增 20.4%（3,630÷3,015−1，營收口徑未揭露，以 ARR 代理）；
# 同業 PANW 用不含 CyberArk、Chronosphere 的營收年增 14.4%（FY2026 營收 11,480 − 併入後貢獻 930，10-K 附註 8；FY2025 9,221）。其餘同業的併購金額小或未揭露，沿用近四季。
OWN_G, PEER_G = 3630 / 3015 - 1, {"PANW": (11480 - 930) / 9221 - 1}
def _org(g, rm):
    import copy, statistics
    g = copy.deepcopy(g); gr = g["growth_ratio"]; q = gr["quarter"]; gg = {}
    for t in gr["peers_used"]:
        gg[t] = PEER_G.get(t) or next(x["g"] for x in rm.build_points(t, True)["pts"] if str(x["qe"]) == q)
    m = statistics.median(gg.values()); k = OWN_G / m / gr["value"]
    gr.update(company_g_raw=gr["company_g"], value_raw=gr["value"], company_g=OWN_G, peer_median_g=m, value=OWN_G / m)
    g["geo_raw"] = g["geo_base"]
    g["psg_reading"] *= k; g["geo_base"] *= k ** 0.5
    for x in ("low", "high"): g["sens"][x] *= k ** 0.5
    for x in ("psg_only", "psg_low", "psg_high"): g["sens"][x] *= k
    g["divergence"] = abs(g["psg_reading"] / g["ps_reading"] - 1); g["divergence_gt_30pct"] = g["divergence"] > 0.30
    g["base_source"] = "PS 與 PSG 兩讀數幾何平均；成長比兩邊剔除併購（Derived）"
    return g
ALT, RELG = _alt_peers()
OUTNAME = f"{VDATE}_Zscaler個股模型_v{VER}.xlsx"
TKJ = os.path.join(HERE, "data", "tokenomics_snapshot_v22.0.json")
TK = json.load(open(TKJ, encoding="utf-8"))
D = datetime.datetime
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); GREY = Font(color="666666")
YELLOW = PatternFill("solid", fgColor="FFF2CC")
YEARS = list(range(2024, 2033)); COLS = {y: CL(3 + i) for i, y in enumerate(YEARS)}   # C..K
HC = {2022: "D", 2023: "E", 2024: "F", 2025: "G", 2026: "H"}                        # Hist 欄
PAIR = "https://www.sec.gov/Archives/edgar/data/"
SRC = {  # 出處縮寫
    "K26": "ZS 10-K FY2026（accession 0001713683-26-000157）" + PAIR + "0001713683/000171368326000157/zs-20260731.htm",
    "R26Q4": "ZS 8-K 附件 99.1 FY2026 Q4 財報新聞稿（accession 0001713683-26-000156；約 2026-09-03）" + PAIR + "0001713683/000171368326000156/zs-07312026_991.htm",
    "R26Q3": "ZS 8-K 附件 99.1 FY2026 Q3 財報新聞稿 " + PAIR + "0001713683/000171368326000095/zs-04302026_991.htm",
    "R26Q2": "ZS 8-K 附件 99.1 FY2026 Q2 財報新聞稿 " + PAIR + "1713683/000171368326000047/zs-01312026_991.htm",
    "R26Q1": "ZS 8-K 附件 99.1 FY2026 Q1 財報新聞稿（2025-11-25）" + PAIR + "1713683/000171368325000203/zs-10312025_991.htm",
    "R25Q4": "ZS 8-K 附件 99.1 FY2025 Q4 財報新聞稿 " + PAIR + "1713683/000171368325000138/zs-07312025_991.htm",
    "R24Q4": "ZS 8-K 附件 99.1 FY2024 Q4 財報新聞稿 " + PAIR + "1713683/000171368324000097/zs-07312024_991.htm",
    "R23Q4": "ZS 8-K 附件 99.1 FY2023 Q4 財報新聞稿 " + PAIR + "1713683/000171368323000099/zs-07312023_991.htm",
    "Q27Q1": "ZS 10-Q FY2027 Q1（季度截至 2026-10-31；2026-12-02 提交；accession 0001713683-26-000257）" + PAIR + "1713683/000171368326000257/zs-20261031.htm",
    "R24Q4B": "（FY2022–FY2023 現金流量表 SBC 取自 R23Q4 與 R24Q4 新聞稿）",
    "CALL4": "Nasdaq.com「Zscaler Q4 Earnings Call Highlights」（法說會摘要，媒體轉述）https://www.nasdaq.com/articles/zscaler-q4-earnings-call-highlights",
    "R27Q1": "ZS 8-K（Item 2.02）附件 99.1 FY2027 Q1 財報新聞稿（2026-11-23；accession 0001193125-26-470942）" + PAIR + "1713683/000119312526470942/d255961dex991.htm",
    "DEAL1": "ZS 8-K 附件 99.1 併購聯合新聞稿（2026-11-23）" + PAIR + "0001713683/000119312526471211/d115803dex991.htm",
    "DEAL2": "ZS 8-K 合併協議摘要（協議日 2026-11-22）" + PAIR + "0001713683/000119312526471211/d115803d8k.htm",
    "SAZ": ("StockAnalysis.com ZS 報價頁 https://stockanalysis.com/stocks/zs/（At close: Nov 27, 2026, 1:00 PM EST）；第二來源 Fox Business 報價頁 https://www.foxbusiness.com/quote?stockTicker=ZS" if MKT_OLD else "software_ai/data/px/closes_" + PX.DATE + ".csv（代號 ZS；Yahoo Finance 日線收盤，未還原股利、交易所當地日期；tools/px.py 讀取）"),
    "SAF": "StockAnalysis.com ZS 預測頁（S&P Global；頁面標 2026-11-26）https://stockanalysis.com/stocks/zs/forecast/",
    "SAS": "StockAnalysis.com ZS 統計頁（2026-11-13 收盤；頁面 2026-11-14 更新）https://stockanalysis.com/stocks/zs/statistics/",
    "YF": "Yahoo Finance https://finance.yahoo.com/quote/ZS/key-statistics/（頁面未標日期）",
    "UE": "software_ai/unit_economics/build_unit_economics.py 的 P 原型輸入（Assumed 區間；變數名稱一致）",
    "RF": ("software_ai/data/batch2_market_params.json：" if "rf" not in PARTS else "software_ai/data/market_params_" + PX.DATE + ".json（rf.US）：") + RFSRC,
    "PSF": "共用庫 software_ai/data/relmult_hist/out/" + PSFILE + "（來源檔 peer_ps.d/" + PSFILE[8:16] + "/zscaler.csv；價格日 " + ("2026-12-02" if "ps" in PARTS else "2026-11-24 至 11-27") + "；股數與 TTM 營收見 data/px/peer_fundamentals_" + PX.DATE + ".csv；Derived）",
}
INC_CO = "公司自訂指標或指引，有對資本市場溝通的動機"
INC_SELL = "賣方預估或目標價，與公司有承銷、研究業務往來"
INC_DATA = "資料商共識取自賣方預估"
INC_DEAL = "併購雙方對資本市場與主管機關溝通的動機"
PEERS = [("PANW", "Palo Alto Networks", "ps_PANW", "pe_PANW", 80.93, "2026-11-24", "StockAnalysis.com PANW 報價頁（At close: Nov 24, 2026）"),
         ("CRWD", "CrowdStrike（併購方）", "ps_CRWD", "pe_CRWD", 140.79, "2026-11-27", "StockAnalysis.com CRWD 報價頁（Nov 27, 2026, 1:00 PM EST）"),
         ("FTNT", "Fortinet", "ps_FTNT", "pe_FTNT", 33.85, "2026-11-13", "StockAnalysis.com FTNT 統計頁（At close: Nov 13, 2026）"),
         ("CHKP", "Check Point", "ps_CHKP", "pe_CHKP", 15.69, "2026-11-27", "StockAnalysis.com CHKP 報價頁（Nov 27, 2026, 1:00 PM EST）"),
         ("NET", "Cloudflare", "ps_NET", "pe_NET", 174.39, "2026-11-13", "StockAnalysis.com NET 報價頁（At close: Nov 13, 2026）"),
         ("OKTA", "Okta", "ps_OKTA", "pe_OKTA", 49.45, "2026-11-25", "StockAnalysis.com OKTA 報價頁（At close: Nov 25, 2026）"),
         ("S", "SentinelOne", "ps_S", "pe_S", 54.93, "2026-11-06", "StockAnalysis.com S 報價頁（At close: Nov 6, 2026）")]

def _nwd(d1, d2):
    """d1 之後到 d2（含）的平日數（交易日近似；不含假日）。"""
    return sum(1 for k in range((d2 - d1).days) if (d1 + datetime.timedelta(k + 1)).weekday() < 5)
PXDD = datetime.date.fromisoformat(PXD)
NSTALE = {tk: _nwd(datetime.date.fromisoformat(PS_DATE[tk]), PXDD) for tk in PS_DATE}
# ====================================================================== 輸入清單
# (key, 項目, 單位, 低, 基準, 高, 標記, 來源, 說明, 來源誘因, 格式)
IN = []
def sec(t): IN.append(("sec", t))
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, item, unit, lo, base, hi, tag, src, note="", inc="", fmt="0.00"):
    IN.append(_tdb.own_row((key, item, unit, lo, base, hi, tag, src, note, inc, fmt), __file__, has_src2=False))
PCT, PCT1, N0, N2 = "0.0%", "0.00%", "#,##0", "#,##0.00"

sec("A. 日期、現價、股數與資產負債（評價日＝FY2026 年底 2026-07-31，最近一期法定資產負債表）")
inp("data_date", "資料截止日（本版最晚一筆輸入）", "日期", None, (D(2026, 11, 27) if MKT_OLD else datetime.datetime.strptime(PXD, "%Y-%m-%d")), None, "Derived", ("研究包 data/facts_zscaler.csv 擷取日 2026-11-29；最晚資料為 2026-11-27 報價" if MKT_OLD else "FY2027 Q1 10-Q（2026-12-02 提交）與共用資料檔收盤；研究包 data/facts_zscaler.csv 擷取日 2026-12-03"), "README 首列分列資料截止日、成品日、股價基準日（原則第 10 節第 41 條）", "", "yyyy-mm-dd")
inp("px_date", "股價基準日（現價日" + ("；2026-11-27 為感恩節次日半日交易）" if MKT_OLD else "）"), "日期", None, D.strptime(PXD, "%Y-%m-%d"), None, "Verified", SRC["SAZ"], "目標時點＝本值加 12 個月（第 26 條）", "", "yyyy-mm-dd")
inp("val_date", "評價日（FY2026 年底資產負債表日）", "日期", None, D(2026, 7, 31), None, "Verified", SRC["K26"] + "；資產負債表", ("FY2027 Q1（至 2026-10-31）預定 2026-12-02 發布（StockAnalysis 頁面所列），尚未發布，不在模型內" if not Q1ON else "FY2027 Q1（至 2026-10-31）10-Q 已於 2026-12-02 提交（現金與短期投資 3,891.2、可轉債帳面 1,696.7；淨現金比 7 月底多約 0.15 十億美元），本版仍沿用 FY2026 年底為評價日：FY2027 全年 FCFF 已含 Q1 現金流（Q1 FCF 416.5），改評價日須拆出期初段，否則重複計入；留待下一版（Recon 1c）。比照 Palo Alto v0.2.2 做法"), "", "yyyy-mm-dd")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "公式", "折現期間自評價日起、持有期間自現價日起，Val 頁並列", "", "yyyy-mm-dd")
inp("px", "現價（" + PXD + " 收盤；已含 CrowdStrike 全股票併購的影響）", "US$", None, PXCL, None, "Verified", SRC["SAZ"], ("兩個報價頁互相一致；前收 230.86（2026-11-25）；2026-11-23 併購宣布前最後收盤約 194.3（Derived，見 Recon 6b）；非交易所原始資料" if MKT_OLD else "共用資料檔單一來源（Yahoo Finance 日線收盤，非交易所原始資料）；2026-11-23 併購宣布前最後收盤約 194.3（Derived，見 Recon 6b）；上一版（v0.2）239.49（2026-11-27）"), "", N2)
inp("sh_out", ("流通股數（2026-11-25，FY2027 Q1 10-Q 封面）" if Q1ON else "流通股數（2026-08-27，10-K 封面）"), "百萬股", None, (164.12871 if Q1ON else 163.054698), None, "Verified", (SRC["Q27Q1"] + "；封面（164,128,710 股，2026-11-25）" if Q1ON else SRC["K26"] + "；封面"), ("封面日期晚於評價日 2026-07-31，處理方式同前版；上一版 163.054698（10-K 封面）" if Q1ON else "封面日期晚於評價日 2026-07-31，處理方式同樣板"), "", "#,##0.0")
inp("rsu", "未歸屬 RSU（全額計入 DCF 股數）", "百萬股", None, (11.866 if Q1ON else 8.879), None, "Verified" if not Q1ON else "Derived", (SRC["Q27Q1"] + "；Note 12（2026-10-31）RSU 與 PSA 合計 12,986 千，減 Note 14 的 PSA（目標）1,120 千＝11,866 千" if Q1ON else SRC["K26"] + "；股權獎酬附註（2026-07-31）"), ("DCF 標準規格第 3 節：RSU 全額；沒收率未揭露。上一版 8.879（2026-07-31）；Q1 新授予 4,784 千（年度授予）、歸屬 1,048 千" if Q1ON else "DCF 標準規格第 3 節：RSU 全額；沒收率未揭露"), "", "#,##0.000")
inp("psu", "未歸屬 PSA（目標；績效型，達標機率無證據）" if Q1ON else "未歸屬 PSA 與承諾 PSA（目標；績效型，達標機率無證據）", "百萬股", None, (1.120 if Q1ON else 1.321), None, "Verified", (SRC["Q27Q1"] + "；Note 14（2026-10-31）未歸屬 PSA（目標）1,120 千，不含績效條件尚未確立者" if Q1ON else SRC["K26"] + "；股權獎酬附註（997 千＋324 千）"), ("只作敏感度（psu_in）；上一版 1.321（含承諾 PSA 324 千；10-Q 不含績效條件尚未確立者，口徑略窄）" if Q1ON else "只作敏感度（psu_in）"), "", "#,##0.000")
inp("psu_in", "PSA 計入比例", "比例", 0, 0, 1, "Assumed", "DCF 標準規格第 3 節（績效型獎酬只作敏感度）", "基準 0，高案全數計入", "", "0.00")
inp("opt", "選擇權流通數（庫藏股法計入）", "百萬股", None, (0.125 if Q1ON else 0.150), None, "Verified", (SRC["Q27Q1"] + "；Note 12（2026-10-31）" if Q1ON else SRC["K26"] + "；股權獎酬附註"), "履約價低於現價者以庫藏股法計入，影響極小", "", "#,##0.000")
inp("opt_k", "選擇權加權履約價", "US$", None, (238.35 if Q1ON else 232.89), None, "Verified", (SRC["Q27Q1"] + "；Note 12（2026-10-31）" if Q1ON else SRC["K26"] + "；股權獎酬附註"), "", "", N2)
inp("cash_0", "現金與短期投資（2026-07-31；無長期投資科目）", "US$M", None, "=h_cash_26+h_sti_26", None, "Derived", SRC["R26Q4"] + "；資產負債表 928.4＋2,545.8", "FY2026 年中現金流出主要為併購（Red Canary 等現金 918）與資本支出", "", N0)
inp("conv", "2028 可轉換票據本金（視為債務；轉換價 439.52 高於現價，價外，不計股數）", "US$M", None, 1725.0, None, "Verified", SRC["K26"] + "；Note 10", "帳面（攤銷後成本）1,696.4、公允價值 1,601.8（Level II）；以本金計債務（G2 第 5 條）。Capped call 屬權益項目，不另列資產。併購協議下票據可依交換比例轉換為 CRWD 股票（未入模型）", "", N0)
inp("sh_q4", "FY2026 Q4 Non-GAAP 稀釋加權股數（期末水準）", "百萬股", None, 166.503, None, "Interested-party", SRC["R26Q4"] + "；調節表 non-GAAP 稀釋股數（含可轉債 if-converted 3.925）", "預測股數起點；FY2027 指引約 173（Interested-party，只在 Recon 對照）", INC_CO, "#,##0.0")

sec("B. 折現率與終值")
inp("rf", "無風險利率（10 年美債）", "%", None, RFV, None, "Verified", SRC["RF"], ("全批統一值；2026-11-26 休市，取 11-25（第二來源 Treasury 同值）；與現價日相差 1 個交易日，未逾期" if MKT_OLD else "全批統一值（共用資料檔 tag：Verified；^TNX 收盤，FRED DGS10 第二來源）；與現價日同日，未逾期；上一版 4.85%（2026-11-25）"), "", PCT1)
inp("rf_date", "無風險利率基準日", "日期", None, D.strptime(RFD, "%Y-%m-%d"), None, "Verified", SRC["RF"], "供逾期天數公式使用", "", "yyyy-mm-dd")
inp("beta", "β（Blume 調整後兩來源中位數）", "x", "=0.67*0.84+0.33", "=MEDIAN(0.67*0.84+0.33,0.67*0.94+0.33)", "=0.67*0.94+0.33", "Derived", SRC["SAS"] + "原始 0.84；" + SRC["YF"] + "原始 0.94", "低／高＝兩來源各自的 Blume 調整值", "", "0.000")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節（預設 5%，區間 4–6%）", "", "", PCT)
inp("kd", "稅前債務成本＝rf＋利差", "%", None, "=rf+0.007", None, "Derived", "同樣板 In 頁 kd（rf＋0.70%）", "票面 0%，經濟成本以 rf＋0.70% 近似；債務只占資本約 4%，影響小", "", PCT1)
inp("g", "永續成長率", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格第 3 節（預設 3%，區間 2–4%）", "", "", PCT)
inp("wacc_adj", "WACC 加減（Sens 用）", "%", -0.01, 0, 0.01, "Assumed", "DCF 標準規格第 4 節：WACC ±1pt", "基準 0", "", PCT)
inp("ronic_x", "RONIC 高於 WACC 的幅度", "%", None, 0, 0.05, "Assumed", "DCF 標準規格第 3 節：RONIC 預設＝WACC", "基準 0（新投資價值中性）", "", PCT)
inp("tv_alt", "終值改用 FCFF×(1＋g) 的替代法（0＝NOPAT 法）", "開關", None, 0, 1, "Assumed", "DCF 標準規格第 4 節", "", "", "0")
inp("tv_end", "永續價值折現時點（1＝最後一個預測年度年底，折現年數＝評價日到該年度年底：ext_on＝0 為 6 年、ext_on＝1 為 11 年；0＝前一版慣例，最後一年期中：5.5／10.5 年）", "0／1", 0, (0 if TV_MID else 1), None, "Derived", "tools/fcff_dcf.py 慣例（工作單 G14 第 2 節第 3 點）：各年現金流期中折現，永續價值視為最後一個預測年度年底的價值；評價日 2026-07-31 至 FY2032 年底 2032-07-31＝6 年（2,192 天÷365＝6.005）、至 FY2037 年底 2037-07-31＝11 年（4,018 天÷365＝11.008）", "量測（v0.2）：永續價值折現年數 ext_on＝1 為 10.5、ext_on＝0 為 5.5，即最後一年期中，比年底少 0.5 年；本版改年底，永續價值現值約降 3%–4%（折現率 8%–9%）。Sens『tv_end 低』案＝終值以最後一年期中折現（前一版慣例）供對照", "", "0")
inp("ev_floor", "情境 DCF 企業價值下限 0（1＝加權用每股價值以 MAX(0, EV) 計；0＝撤回，用原始讀數）", "0／1", 0, 1, None, "Assumed", "工作單 G9 第 1 條（企業價值為負的情境不以負值拉低加權）；比照 software_ai/crowdstrike/ 的 ev_floor；第二批獨立核對必修（2026-11-29）", "只影響 EV 小於 0 的情境（目前情境 C）；原始 EV 與原始每股價值照列在 PL、Val 頁；撤回方式：本列基準改 0，或 Sens『ev_floor 低』案", "", "0")

sec("C. 命題模組（原型 P 按防護範圍計價；變數名稱與 software_ai/unit_economics 一致，v0.2 改讀 unit_economics）")
inp("P_mod", "每受保護單位模組數", "個", 2, 4, 7, "Assumed", SRC["UE"], "ZS 不揭露受保護使用者數與模組採用分布；只作比例尺（單位數由 ARR 反推）", "", "0.0")
inp("P_px", "每模組每受保護單位年價", "US$/年", 8, 20, 40, "Assumed", SRC["UE"], "同上，只影響單位數與推論成本占比的尺度，不影響營收", "", N2)
inp("P_rho", "代理（非人類流量）單價 ÷ AI 前單位單價", "x", 0.02, 0.10, 0.30, "Assumed", SRC["UE"], "ZS 稱以非席位（計量）模式對非使用者流量計價（10-K）；單價無揭露", "", "0.00")
inp("P_n26", "受保護代理單位數（每 1 個 AI 前單位）FY2026", "個", 0.02, 0.05, 0.15, "Assumed", SRC["UE"] + "；佐證方向（非量值）：非席位計量產品占新增與加購 ACV 約 30%、ARR 年增逾 100%（法說會，Interested-party）", "只計被納入計價者", "", "0.00")
inp("P_m26", "模組加購（占 AI 前單位營收）FY2026", "%", 0.0, 0.02, 0.05, "Assumed", SRC["UE"] + "；佐證方向：Z-Flex 用戶 ARR 平均增加近 30%（法說會，Interested-party）", "", "", PCT)
inp("P_e26", "AI 原生競爭造成的價格侵蝕 FY2026", "%", 0.0, 0.01, 0.03, "Assumed", SRC["UE"], "", "", PCT)
inp("P_k26", "AI 資安分析次數（每單位每年）FY2026", "次/年", 1, 4, 10, "Assumed", SRC["UE"], "任務固定為 Tokenomics 任務 3「單代理（工具迴圈）」；公司未揭露 token 量或任務量（G2 第 1 條無揭露可校準）", "", N0)
inp("P_tier", "分析使用的模型層級（1 Luna／2 Terra／3 Sol／4 Astra）", "序號", 1, 2, 3, "Assumed", SRC["UE"], "大量告警用中低層級；選哪一層屬類比", "", "0")
inp("g_px", "模型 API 市場單價年變化｜待 AI供應鏈 登錄", "%/年", -0.50, -0.25, 0.0, "Assumed", SRC["UE"], "Tokenomics 契約無未來單價路徑名稱，依工作單以區間作敏感度", "", PCT)
inp("g_tok", "每任務 token 數年變化", "%/年", 0.0, 0.20, 0.50, "Assumed", SRC["UE"], "代理迴圈加長、思考加深", "", PCT)
inp("ovh", "實際工作負載 token ÷ Tokenomics 參考工作負載", "x", 1.0, 3.0, 8.0, "Analogy", SRC["UE"], "重試、驗證、長上下文；類比證據見 unit_economics README", "", "0.0")
for k, lab, a, b, c, why, rng in [("n32", "受保護代理單位數 FY2032", 1.5, 0.8, 0.2, ("樂觀：代理部署加速、對代理流量另行計價", "保守：代理流量由雲端與模型商內建、不另計價"), "P_n32 區間 0.20–3.00"),
                                   ("m32", "模組加購 FY2032", 0.18, 0.10, 0.03, ("樂觀：Zero Trust 平台化加購帶動", ""), "P_m32 區間 3–25%"),
                                   ("e32", "價格侵蝕 FY2032", 0.02, 0.05, 0.12, ("樂觀：AI 原生新進者未取得價格影響力", "保守：基礎零信任功能被併購後大平台捆綁、拉低單價"), "P_e32 區間 0–15%"),
                                   ("k32", "AI 資安分析次數 FY2032", 100, 40, 15, ("樂觀情境代理活動多，分析次數與推論成本同步較高", ""), "P_k32 區間 10–150")]:
    f = N0 if k == "k32" else (PCT if k in ("m32", "e32") else "0.00")
    u = "次/年" if k == "k32" else ("%" if k in ("m32", "e32") else "個")
    for L, v, nm in (("A", a, "樂觀"), ("B", b, "基準"), ("C", c, "保守")):
        note = why[0] if L == "A" else (why[1] if L == "C" else "")
        inp(f"{k}_{L}", f"情境 {L}：{lab}", u, None, v, None, "Assumed", SRC["UE"] + f"（{rng}）", note, "", f)

sec("D. 營收線驅動（單一營收線＝年平均 ARR × 營收轉換率；ARR＝受保護單位 × 每單位營收）")
inp("gu_27", "受保護單位數年增 FY2027", "%", 0.13, 0.17, 0.21, "Assumed", "類比：ARR 年增 FY2025 22%（Interested-party）→ FY2026 不含 Red Canary 20.4%（Derived：3,630÷3,015−1）；減速約 1.6pt／年，延伸一步；ARR 同時含每單位營收變化，故單位增幅略低於 ARR 增幅", "FY2027 起線性收斂到 FY2032；不以公司指引校準（FY2027 指引 ARR 年增 16.6–17.4% 只在 Recon 對照）", "", PCT)
inp("gu_32", "受保護單位數年增 FY2032", "%", 0.05, 0.08, 0.11, "Assumed", "同上（無證據支持 FY2032 水準，區間 5–11%）", "", "", PCT)
inp("k_conv", "營收轉換率（營收 ÷ 年初年末 ARR 平均 × 1,000）", "x", 0.95, 0.981, 1.00, "Derived", "FY2025：2,673.1÷((2,471＋3,015)÷2)＝0.974（FY2024 ARR 為 Derived）；FY2026：3,352.5÷((3,015＋3,771)÷2)＝0.988；基準取兩年平均", "營收落後 ARR 的程度；Hist 頁列兩年實測值", "", "0.000")
inp("tail_dist", "通路集中事件（FY2028 一次性損失受保護單位比例）", "%", 0.0, 0.0, 0.10, "Assumed", SRC["K26"] + "；Item 1A：前五大通路夥伴及其關係企業占 FY2026 營收 31%（FY2025 28%）", "事件型尾端風險（第 19 條）：基準 0", "", PCT)

sec("E. 利潤、現金流與股數（基準＝FY2026 實績為起點；費用率依歷史規模經濟延伸，低案全期持平；第 35 條與 G3 第 1 條）")
inp("nm_0", "Non-GAAP 營業利益率（扣 AI 增量後的核心率）", "%", 0.20, "=h_ngebit_26/h_rev_26", 0.25, "Interested-party", SRC["R26Q4"] + "；調節表（767.1÷3,352.5）", "公司自訂 non-GAAP；FY2027 指引 924–932 只在 Recon 對照", INC_CO, PCT)
inp("nm_up", "Non-GAAP 營業利益率每年改善", "pt/年", 0, 0.0125, 0.020, "Derived", "FY2024 20.4% → FY2025 21.7%（+1.3pt）→ FY2026 22.9%（+1.2pt）：取最近兩年斜率 1.25pt；FY2023→FY2024 +5.5pt 不採（早期規模效應）；高案 2pt", "G3 第 1 條：仍在擴張期的公司費用率不凍結；低案＝全期持平（下緣）", INC_CO, "0.00%")
inp("sbc_pct", ("股票薪酬（SBC 及相關雇主薪資稅）占營收" if SBC_RECON else "股票薪酬（SBC；現金流量表口徑，不含雇主薪資稅）占營收"), "%", (0.20 if SBC_RECON else 0.195), ("=h_sbc_26/h_rev_26" if SBC_RECON else "=h_sbcnc_26/h_rev_26"), (0.28 if SBC_RECON else 0.275), "Derived", (SRC["R26Q4"] + "；調節表 841.6÷3,352.5" if SBC_RECON else SRC["R26Q4"] + "；現金流量表 SBC 費用 821.9÷3,352.5"), ("DCF 以 NOPAT 扣股票薪酬、不加回；歷史占營收：FY2022 39.4%、FY2023 28.3%、FY2024 25.3%、FY2025 25.6%、FY2026 25.1%" if SBC_RECON else "G14 口徑統一（工作單第 2 節第 6 點）：股票薪酬占營收一律用現金流量表口徑（不含雇主薪資稅），歷史列、明確期預測列與 sbc_term 同一口徑。歷史占營收（現金流量表口徑）：FY2022 37.5%、FY2023 27.5%、FY2024 24.3%、FY2025 24.7%、FY2026 24.5%；上一版取調節表口徑（含雇主薪資稅）25.1%，差 0.6 個百分點。Sens 低／高原為 20%／28%，隨口徑下調 0.5 個百分點（約等於量測差 0.6）為 19.5%／27.5%；雇主薪資稅另列（In 頁 ptax，基準 0.588%，PL 頁雇主薪資稅列，GAAP EBIT 與 DCF 扣除）"), "", PCT)
inp("ptax", "雇主薪資稅占營收（隨股票薪酬發放的雇主負擔稅；現金支出，留在 Non-GAAP 成本之外，GAAP EBIT 與 DCF 扣除）", "%", 0.0, ("=(h_sbc_26-h_sbcnc_26)/h_rev_26" if not SBC_RECON else 0.0), (0.0 if SBC_RECON else 0.010), "Derived", ("前一版口徑（調節表含稅）已把雇主薪資稅併入股票薪酬，本項為 0" if SBC_RECON else "Hist 頁：公司調節表「SBC 及相關雇主薪資稅」減現金流量表 SBC 費用，FY2026（2026-07-31 止年度）841.648 − 821.923 ＝ 19.725，占營收 0.588%（" + SRC["R26Q4"] + "）"), ("G14 口徑統一後的補列（主串工程決定，四家一致）：股票薪酬一律用現金流量表口徑，雇主薪資稅另列為現金費用，預測期、延伸期與終值期都扣（PL 頁雇主薪資稅列）。歷史占營收：FY2022 1.9%、FY2023 0.8%、FY2024 1.0%、FY2025 0.9%、FY2026 0.6%，取最近年度；低案 0（撤回，回到不扣的讀數）、高案 1.0%（約 FY2024–FY2025 水準）。ptax 不隨 sbc_dn 或 sbc_term 變動（Assumed）；non-GAAP 營業利益率不含雇主薪資稅，故扣除是在 non-GAAP 之外" if not SBC_RECON else ""), "", "0.000%")
inp("sbc_dn", "SBC 占營收每年下降", "pt/年", 0, 0.004, 0.010, "Assumed", "歷史：FY2022–FY2024 每年降約 7pt（早期），FY2024–FY2026 近乎持平（現金流量表口徑 24.3% → 24.5%）；最近三年沒有可觀察的規模經濟，故基準取低值 0.4pt（Assumed），低案＝全期持平", "G3 第 1 條要求有證據才延伸；證據只有早期；承重 Assumed（見 README）", "", "0.00%")
inp("sbc_reg", "股票薪酬終端年常態化（1＝SBC 依 FY2022–FY2026 五年「固定＋變動」回歸；0＝基準：占營收比逐年下降 sbc_dn）", "0／1", None, 0, 1, "Assumed", "第二批獨立核對建議項（2026-11-29）；回歸＝Hist 頁 SBC 對營收的 INTERCEPT／SLOPE（FY2022–FY2026 五點）", "只放 Sens 高案，不進基準：回歸使占營收比隨規模往斜率（sbc_b）收斂，是主導 DCF 的判斷題（見 README）；五點樣本、早期占比高，外推屬 Assumed", "", "0")
inp("sbc_a", "SBC 對營收回歸：固定部分（截距）", "US$M", None, ("=INTERCEPT(Hist!D{HR_sbc}:H{HR_sbc},Hist!D{HR_rev}:H{HR_rev})" if SBC_RECON else "=INTERCEPT(Hist!D{HR_sbcnc}:H{HR_sbcnc},Hist!D{HR_rev}:H{HR_rev})"), None, "Derived", ("Hist 頁 FY2022–FY2026 五年 SBC（調節項）對營收的最小平方回歸" if SBC_RECON else "Hist 頁 FY2022–FY2026 五年 SBC（現金流量表口徑）對營收的最小平方回歸"), "只在 sbc_reg＝1 時使用", "", "#,##0.0")
inp("sbc_b", "SBC 對營收回歸：變動部分（斜率；趨近的長期占營收比）", "比例", None, ("=SLOPE(Hist!D{HR_sbc}:H{HR_sbc},Hist!D{HR_rev}:H{HR_rev})" if SBC_RECON else "=SLOPE(Hist!D{HR_sbcnc}:H{HR_sbcnc},Hist!D{HR_rev}:H{HR_rev})"), None, "Derived", "同上", "營收放大時 SBC 占營收比向本值收斂（下限）；只在 sbc_reg＝1 時使用", "", "0.0000")
if SBC_RECON:
    inp("sbc_nc", "SBC 及薪資稅中屬非現金的比例", "比例", None, "=h_sbcnc_26/h_sbc_26", None, "Derived", "現金流量表 SBC 費用 821.9÷調節表 841.6（差額為雇主薪資稅，屬現金）", "", "", "0.0000")
inp("ext_on", "是否設延伸期 FY2033–FY2037（1＝設；0＝撤回，終值直接接 FY2032 年底，即 v0.1 口徑）", "0／1", 0, 1, None, "Assumed", "G13b（專案負責人 2026-12-02 決定：G13 複製到無延伸期的模型，採加 5 年延伸期）", "FY2032 營收年增仍有 10.7%（情境 B），直接接永續價值不符終值前須降到永續成長率的前提；撤回後 EV、DCF 目標價與加權目標價與 v0.1 逐格相同（Sens『ext_on 低』案）。延伸期內 non-GAAP 營業利益率鎖在 FY2032 水準（Assumed，見 PL 頁 GAAP EBIT 利益率口徑列說明）", "", "0")
inp("sbc_term", "延伸期終點（FY2037）與終值期 SBC（" + ("含雇主薪資稅" if SBC_RECON else "現金流量表口徑，不含雇主薪資稅") + "）占營收", "%", 0.08, 0.115, 0.15, "Analogy", "G13／G13b（專案負責人 2026-12-02）：區間 8%–15% 由專案負責人指定。類比依據只有 2 家（本 repo 模型 Hist 頁，現金流量表口徑、不含雇主薪資稅" + ("，比本項口徑低約 0.2–0.5 個百分點" if SBC_RECON else "，與本項同口徑；G14 口徑統一：上一版 v0.2 本項文字寫含雇主薪資稅、延伸期起點卻是調節表含稅占比 22.7%，約 0.6 個百分點的口徑差被當成占比下降，本版更正") + "）：Adobe FY2023–FY2025 為 8.9%、8.5%、8.2%，近四季 8.0%；HubSpot FY2023–FY2025 為 19.9%、19.2%、16.9%，近四季 14.0%（三年降約 6 個百分點，支持「占比隨成熟下降」，但 FY2025 仍高於區間上緣 15%）。基準取區間中點 11.5%（區間類比，不是點估計；低／高＝8%／15% 見 Sens）", "FY2033–FY2037 由 FY2032 占比線性收斂到本值，終值期沿用。本公司自身歷史（Hist 頁 SBC 現金流量表口徑，不含雇主薪資稅 ÷ 營收）：FY2022 37.5%、FY2023 27.5%、FY2024 24.3%、FY2025 24.7%、FY2026 24.5%（調節表含雇主薪資稅口徑 39.4%、28.3%、25.3%、25.6%、25.1%，差 0.6–1.9 個百分點）。FY2022–FY2024 曾下降約 13 個百分點（早期規模效應），但 FY2024–FY2026 近乎持平，最近三年沒有可觀察的下降；收斂只有同業類比、沒有公司自身證據，故保留 sbc_conv 開關與 Sens『不收斂』案。另一項假設（Assumed）：SBC 降下來的部分全數變成 GAAP 營業利益，即 non-GAAP 營業利益率鎖在 FY2032 水準、沒有改發現金薪酬；改發現金的比例見 sbc_cash（Sens 有 50% 案）", "", PCT)
inp("sbc_conv", "延伸期 SBC 占營收是否向 sbc_term 收斂（1＝收斂；0＝撤回，維持 FY2032 占比，只加延伸期）", "0／1", 0, 1, None, "Assumed", "G13（專案負責人 2026-12-02）：預設收斂、可撤回", "只影響 FY2033 起的 GAAP 營業利益與終值；明確期（FY2027–FY2032）不變。Sens『sbc_conv 低』案＝只加延伸期、不收斂", "", "0")
inp("sbc_cash", "延伸期 SBC 占比下降部分改發現金薪酬的比例（0＝全數變成 GAAP 營業利益；1＝全數改發現金，利益率不變）", "比例", 0, 0, 0.5, "Assumed", "G13 獨立核對補充（2026-12-02）：基準 0 沒有證據；高值 0.5 只作敏感度", "可證偽指標：non-GAAP 營業利益率是否隨 SBC 占比下降而下降", "", "0.00")
inp("ext_cx", "延伸期資本支出占營收是否由 FY2032 比率走向終值隱含再投資水準 c37（1＝走向 c37；0＝維持 FY2032 比率）", "0／1", 0, 1, None, "Assumed", "G13b 定稿（2026-12-02，工作單 1.2 第 5 點；工程決定）：延伸期第 k 年資本支出占營收＝c32＋ext_cx×(c37−c32)×k÷5（可升可降）；c37＝折舊占營收＋FY2037 營運資金淨流入占營收＋(g÷RONIC)×MAX(0, FY2037 NOPAT)÷FY2037 營收（PL 頁 c37 列），使 FY2037 FCFF＝NOPAT×(1−g÷RONIC)（PL 頁 FY2037 FCFF÷NOPAT 列），與永續價值公式隱含的再投資率一致", "沿革：首輪維持 FY2032 比率（延伸期隱含的新增投資報酬率過低）；第一版補充改成收斂到折舊占營收，獨立核對者指出那等於零淨再投資卻仍成長、且與終值隱含再投資（g÷RONIC）接不上，偏樂觀。定稿改為 FY2037 與終值年前後自洽；營運資金流入已併入 c37，所以延伸期營運資金不另設收斂。這是無證據可比的工程決定（Assumed）：假設 FY2037 淨再投資剛好等於 g÷RONIC×NOPAT。依據：docs/plan/個股DCF標準規格.md 第 1、3 節。Sens『ext_cx 低』案＝維持 FY2032 比率", "", "0")
inp("amort_run", "收購無形資產年攤銷（年化最近一季）", "US$M", 40, ("=4*q1_amort" if Q1ON else "=4*h_amq4_26"), 70, "Derived", (SRC["Q27Q1"] + "；FY2027 Q1 現金流量表 12.604×4（上一版 FY2026 Q4 12.28×4）" if Q1ON else SRC["R26Q4"] + "；Q4 12.28×4"), "餘額 214.4（2026-07-31；2026-10-31 為 201.8）；受剩餘餘額限制（MIN）；SPLXAI、SquareX、Symmetry 為近期小型併購", "", N0)
inp("rst_27", "重組費用 FY2027（2026-09-01 承諾，縮編約 3%）", "US$M", 30.0, 31.5, 33.0, "Interested-party", SRC["K26"] + "；期後事項附註：30.0–33.0，多數在 FY2027 上半年", "GAAP 一次性項目；non-GAAP 調節項", INC_CO, "#,##0.0")
inp("acq_27", "併購相關費用 FY2027（不含 CrowdStrike 交易費用）", "US$M", 0, 5, 20, "Assumed", SRC["R26Q4"] + "；FY2026 5.0、FY2025 1.3", "CrowdStrike 交易費用（雙方財務顧問等）未入模型", "", N0)
inp("acq_28", "併購相關費用 FY2028", "US$M", 0, 0, 10, "Assumed", "同上", "FY2029 起 0", "", N0)
inp("ysd", "現金與投資淨利息收益率（占期初餘額；利息收入減利息費用與其他）", "%", 0.025, "=h_oth_26/AVERAGE(h_cashinv_25,cash_0)", 0.045, "Derived", SRC["R26Q4"] + "；(136.1−11.8−8.2)÷平均現金與投資 3,523", "公允價值變動不預測；FY2026 年底現金與短期投資 3,474（前一年 3,572）", "", PCT)
inp("tax", "Non-GAAP 稅率（預測 non-GAAP 淨利用）", "%", 0.18, 0.21, 0.25, "Interested-party", SRC["R26Q4"] + "；FY2026 起長期 non-GAAP 稅率 21%（原 23%）", "公司自訂；僅用於 non-GAAP 淨利與 EPS 展示列", INC_CO, PCT)
inp("tax_floor", "GAAP 所得稅費用占營收（GAAP 稅前接近零或為負時的下限）", "%", None, "=h_tax_26/h_rev_26", None, "Derived", SRC["R26Q4"] + "；46.0÷3,352.5", "ZS 有 GAAP 稅前損失仍有稅費（海外與州稅，美國遞延稅資產全額備抵）；GAAP 稅＝MAX(下限×營收, non-GAAP 稅率×GAAP 稅前)", "", "0.00%")
inp("tax_dcf", "DCF 現金稅率（NOPAT 用；GAAP EBIT 為負時不計稅負益）", "%", 0.10, 0.21, 0.25, "Assumed", SRC["K26"] + "；已付所得稅 54.1（FY2026，約 non-GAAP 稅前 891 的 6%）；聯邦 NOL 1,062.9、備抵評價 1,086.8", "NOL 與股票薪酬抵減使現金稅率低於 21% 的時間長度無證據；基準取公司長期 non-GAAP 稅率；第 40 條：差距大於 3 個百分點故列 Sens 低案 10%", "", PCT)
inp("dep_pct", "折舊（不含收購無形資產攤銷）占營收", "%", 0.035, "=h_dep_26/h_rev_26", 0.06, "Derived", SRC["R26Q4"] + "；現金流量表 148.5÷3,352.5（FY2025 3.9%、FY2024 3.1%）", "", "", PCT)
inp("cx_pct", "資本支出占營收（含資本化內部使用軟體；FY2024–FY2026 平均）", "%", 0.08, "=AVERAGE((h_cx_24+h_csw_24)/h_rev_24,(h_cx_25+h_csw_25)/h_rev_25,(h_cx_26+h_csw_26)/h_rev_26)", 0.105, "Derived", SRC["R26Q4"] + "；FY2024 9.0%、FY2025 9.2%、FY2026 10.5%", "FY2026 第四季為趕在硬體漲價前採購（資本支出與資本化軟體 218.5）；公司稱記憶體、儲存與處理器價格使資本支出維持偏高（法說會）；基準取三年平均、高案取 FY2026 水準", "", PCT)
inp("nwc_r", "營運資金淨流入 ÷ 營收增量（含遞延收入）", "比率", 0.20, 0.35, 0.50, "Derived", "殘差：OCF − (淨損＋股票薪酬費用＋折舊攤銷＋債務成本攤銷) ÷ 營收增量：FY2025 0.45、FY2026 0.25（Derived；殘差含遞延合約取得成本攤銷與資本化、租賃等項目，未逐項拆）", "基準取兩年平均；逐項待補（第 23 條）", "", "0.00")
inp("bb", "年度買回（占用現金，不計入 DCF）", "US$M", 0, 0, 500, "Assumed", SRC["K26"] + "；Item 5：第四季無發行人購買", "歷史無買回紀錄與授權（授權細節未找到）；高案 500 只作敏感度", "", N0)
inp("dil", "年度淨發行（股票薪酬與併購股票對價）占股數", "%", 0.015, 0.026, 0.040, "Derived", "普通股面額帳面 159→163（千美元，FY2025→FY2026，約 +2.5%；含 Red Canary 等限制型股票）", "無直接揭露年度淨發行；不以公司指引股數校準", "", PCT)
inp("cogs_sh", "營業成本占總成本（營業成本＋營業費用）", "比例", None, "=h_cogs_26/(h_cogs_26+h_opex_26)", None, "Derived", SRC["R26Q4"] + "；777.6÷(777.6＋2,708.2)", "只決定營業成本與營業費用的切分，不影響營業利益", "", "0.0000")

sec("F. 目標價規則與同業")
inp("w_dcf", "目標價中 DCF 的權重（其餘＝同業 P/S 的 Comparable）", "%", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節（預設各半）", "", "", PCT)
inp("tp_wA", "情境權重 A", "%", None, 0.25, None, "Assumed", "原則第 8 節（25／50／25）", "", "", PCT)
inp("tp_wB", "情境權重 B", "%", None, 0.50, None, "Assumed", "同上", "", "", PCT)
inp("tp_wC", "情境權重 C", "%", None, 0.25, None, "Assumed", "同上", "", "", PCT)
for tk, nm, kps, kpe, pev, pdt, psrc in PEERS:
    inp(kpe, f"同業前瞻本益比 {nm}（{tk}）", "x", None, pev, None, "Interested-party", psrc, f"分母為共識 NTM EPS（資料商未標精確期間）；價格日 {pdt}；US GAAP；對照列，不進目標價", INC_DATA, "0.00")
inp("pe_own", "ZS 資料商前瞻本益比（現價 ÷ FY2027 共識 non-GAAP EPS）", "x", None, "=px/cons_eps27", None, "Derived", SRC["SAF"] + "；FY2027 共識 EPS 4.96", "資料商統計頁 2026-11-13 的前瞻本益比 39.22 為當時股價 192.47，已過時；本列以現價重算（會計年度口徑，非 NTM）", INC_DATA, "0.00")
inp("ps_date", "同業 P/S 目標價格日", "日期", None, D.strptime(PXD, "%Y-%m-%d"), None, "Derived", SRC["PSF"], "非目標日者逐家列在「同業 P/S」各列說明與 Recon 第 4 節；與現價日相差超過 2 個交易日者標逾期（第 15 條）", "", "yyyy-mm-dd")
_stale = "、".join(PSG["stale"]) or "無"
for tk, nm, kps, kpe, pev, pdt, psrc in PEERS:
    inp(kps, f"同業 P/S {nm}（{tk}；價格日 {PS_DATE[tk]}）", "x", None, PSG["peers"][tk], None, "Derived", SRC["PSF"], f"股權口徑（市值÷最新 TTM 營收）；價格日 {PS_DATE[tk]}，與現價日相差 {NSTALE[tk]} 個交易日" + ("；逾期（相差超過 2 個交易日）" if NSTALE[tk] > 2 else "；未逾期") + ("；收購方，價格受併購交易影響" if tk == "CRWD" else ""), "", "0.00")
inp("rel_adj", "相對倍數調整係數（本公司 ÷ 同業中位數的歷史相對倍數；套用於同業 P/S 主腿）", "x", "=rel_lo", "=rel_med", "=rel_hi", "Derived", "共用庫 software_ai/data/relmult_hist/out/zscaler.json（" + RELJ["generated"] + "）；成長比兩邊剔除併購（本公司用不含 Red Canary 的 ARR 年增 20.4%，PANW 用不含 CyberArk 與 Chronosphere 的 14.4%）；base_source：" + RELG["base_source"] + "；同業 " + "、".join(RELG["peers"]) + "；RelHist 頁逐點", "基準＝PS 與 PSG 兩讀數的幾何平均；低／高＝共用庫 sens.low／sens.high；ps_only、psg_only 另列 Sens 案；列入承重輸入（第 18 條）", "", "0.00")

sec("G. 只作對照的公司指引與共識（不進模型；指引為 Interested-party，只作參照，不作基準值）")
for k, it, u, v, f in [
    ("g_rev_lo", "FY2027 營收指引（低）", "US$M", 3908, N0), ("g_rev_hi", "FY2027 營收指引（高）", "US$M", 3938, N0),
    ("g_arr_lo", "FY2027 ARR 指引（低）", "US$M", 4396, N0), ("g_arr_hi", "FY2027 ARR 指引（高）", "US$M", 4426, N0),
    ("g_ngop_lo", "FY2027 Non-GAAP 營業利益指引（低）", "US$M", 924, N0), ("g_ngop_hi", "FY2027 Non-GAAP 營業利益指引（高）", "US$M", 932, N0),
    ("g_eps_lo", "FY2027 Non-GAAP 稀釋 EPS 指引（低）", "US$", 4.86, N2), ("g_eps_hi", "FY2027 Non-GAAP 稀釋 EPS 指引（高）", "US$", 4.90, N2),
    ("g_sh", "FY2027 稀釋股數指引（約）", "百萬股", 173, N0), ("g_fcf_lo", "FY2027 自由現金流率指引（低）", "%", 0.230, PCT), ("g_fcf_hi", "FY2027 自由現金流率指引（高）", "%", 0.235, PCT),
    ("g_q1_rev_lo", "FY2027 Q1 營收指引（低）", "US$M", 935, N0), ("g_q1_rev_hi", "FY2027 Q1 營收指引（高）", "US$M", 939, N0),
    ("g_q1_op_lo", "FY2027 Q1 Non-GAAP 營業利益指引（低）", "US$M", 215, N0), ("g_q1_op_hi", "FY2027 Q1 Non-GAAP 營業利益指引（高）", "US$M", 217, N0),
    ("g_q1_eps_lo", "FY2027 Q1 Non-GAAP 稀釋 EPS 指引（低）", "US$", 1.15, N2), ("g_q1_eps_hi", "FY2027 Q1 Non-GAAP 稀釋 EPS 指引（高）", "US$", 1.16, N2)]:
    inp(k, it, u, None, v, None, "Interested-party", SRC["R26Q4"] + "；Financial Outlook（約 2026-09-03）", "公司已於 2026-11-23 撤回（FY2027 Q1 新聞稿），只作歷史對照；只作對照，不進模型", INC_CO + "；只作對照，不進模型", f)
for k, it, u, v, f in [
    ("g0_rev_lo", "FY2026 營收指引（低；2025-09 初始）", "US$M", 3265, N0), ("g0_rev_hi", "FY2026 營收指引（高；初始）", "US$M", 3284, N0),
    ("g1_rev_lo", "FY2026 營收指引（低；Q1 後 2025-11-25）", "US$M", 3282, N0), ("g1_rev_hi", "FY2026 營收指引（高；Q1 後）", "US$M", 3301, N0),
    ("g2_rev_lo", "FY2026 營收指引（低；Q2 後）", "US$M", 3309, N0), ("g2_rev_hi", "FY2026 營收指引（高；Q2 後）", "US$M", 3322, N0),
    ("g3_rev_lo", "FY2026 營收指引（低；Q3 後）", "US$M", 3329.5, "#,##0.0"), ("g3_rev_hi", "FY2026 營收指引（高；Q3 後）", "US$M", 3332.5, "#,##0.0"),
    ("g0_op_lo", "FY2026 Non-GAAP 營業利益指引（低；初始）", "US$M", 728, N0), ("g0_op_hi", "FY2026 Non-GAAP 營業利益指引（高；初始）", "US$M", 736, N0),
    ("g3_op_lo", "FY2026 Non-GAAP 營業利益指引（低；Q3 後）", "US$M", 755, N0), ("g3_op_hi", "FY2026 Non-GAAP 營業利益指引（高；Q3 後）", "US$M", 757, N0),
    ("g0_arr_lo", "FY2026 ARR 指引（低；初始）", "US$M", 3676, N0), ("g0_arr_hi", "FY2026 ARR 指引（高；初始）", "US$M", 3698, N0),
    ("g3_arr_lo", "FY2026 ARR 指引（低；Q3 後）", "US$M", 3740, N0), ("g3_arr_hi", "FY2026 ARR 指引（高；Q3 後）", "US$M", 3749, N0),
    ("g4q_rev_lo", "FY2026 Q4 營收指引（低；Q3 後）", "US$M", 875, N0), ("g4q_rev_hi", "FY2026 Q4 營收指引（高）", "US$M", 878, N0),
    ("g4q_op_lo", "FY2026 Q4 Non-GAAP 營業利益指引（低）", "US$M", 206, N0), ("g4q_op_hi", "FY2026 Q4 Non-GAAP 營業利益指引（高）", "US$M", 208, N0),
    ("g4q_eps_lo", "FY2026 Q4 Non-GAAP 稀釋 EPS 指引（低）", "US$", 1.08, N2), ("g4q_eps_hi", "FY2026 Q4 Non-GAAP 稀釋 EPS 指引（高）", "US$", 1.09, N2)]:
    inp(k, it, u, None, v, None, "Interested-party", SRC["R25Q4"] + "；" + SRC["R26Q1"] + "；" + SRC["R26Q2"] + "；" + SRC["R26Q3"] + "（各期 Financial Outlook）", "FY2026 指引沿革，只作對照（指引 vs 實績），不進模型", INC_CO + "；只作對照，不進模型", f)
inp("acq_rc", "Red Canary 收購對價（現金；2025-08-01 完成）", "US$M", None, 651.4, None, "Verified", SRC["K26"] + "；企業合併附註", "營收與損失貢獻：未找到（附註 6 未取得）；只作對照，不進模型", "", "#,##0.0")
inp("arr_rc", "Red Canary 的 ARR 貢獻（FY2026 Q4）", "US$M", None, 141, None, "Interested-party", SRC["R26Q4"], "ARR 不含 Red Canary 3,630（年增 20%）；只作對照，不進模型", INC_CO, N0)
inp("cons_rev27", "共識 FY2027 營收", "US$M", None, 3940, None, "Interested-party", SRC["SAF"], "44 家；頁面摘要 3.94 十億，明細表 3.9 十億（高 4.0、低 3.9，四捨五入）；只作對照，不進模型", INC_SELL + "；只作對照，不進模型", N0)
inp("cons_eps27", "共識 FY2027 Non-GAAP EPS", "US$", None, 4.96, None, "Interested-party", SRC["SAF"], "44 家（高 5.41、低 4.57）；只作對照，不進模型", INC_SELL + "；只作對照，不進模型", N2)
inp("cons_rev28", "共識 FY2028 營收（摘要卡）", "US$M", None, 4600, None, "Interested-party", SRC["SAF"], "只作對照；明細表未取得，家數未顯示", INC_SELL + "；只作對照，不進模型", N0)
inp("cons_eps28", "共識 FY2028 Non-GAAP EPS（摘要卡）", "US$", None, 5.68, None, "Interested-party", SRC["SAF"], "只作對照；家數未顯示", INC_SELL + "；只作對照，不進模型", N2)
inp("cons_tp", "賣方平均目標價（43 家；中位 260、低 170、高 340）", "US$", 170, 256.83, 340, "Interested-party", SRC["SAF"] + "（2026-11-26）", "多數在 2026-11-23 併購宣布後調整，目標價與併購條件相互牽動；只作對照，不進模型", INC_SELL + "；只作對照，不進模型", N2)

sec("H. CrowdStrike 全股票併購（2026-11-23 公告；未交割，不入模型，只作對照）")
inp("dl_ratio", "交換比例（每 1 股 ZS 換 CRWD 股數）", "x", None, 1.135, None, "Verified", SRC["DEAL2"], "全股票；若發行超過 CRWD 流通股 20% 則降低比例並補現金（Nasdaq 規則）；ZS 股東投票支持協議約 34%", INC_DEAL, "0.000")
inp("dl_val", "公告隱含每股價值（2026-11-20 CRWD 收盤）", "US$", None, 260.41, None, "Verified", SRC["DEAL1"], "溢價約 34%（對 ZS 2026-11-20 收盤）；企業價值約 43.9 十億（公告用語）", INC_DEAL, N2)
inp("dl_crwd", "CRWD 收盤價（" + PXD + "）", "US$", None, CRWD_CL, None, "Verified", ("StockAnalysis.com CRWD 報價頁 https://stockanalysis.com/stocks/crwd/（Nov 27, 2026, 1:00 PM EST；前收 209.30）；歷史價頁 https://stockanalysis.com/stocks/crwd/history/（11-20 收盤 229.44，× 1.135＝260.41，與公告值一致；11-27 收盤 217.20）" if MKT_OLD else "software_ai/data/px/closes_" + PX.DATE + ".csv（代號 CRWD；Yahoo Finance 日線收盤，未還原股利）；2026-11-20 收盤 229.44 × 1.135 ＝ 260.41 與公告值一致（上一版 StockAnalysis 歷史價頁）；上一版 11-27 收盤 217.20"), ("半日交易收盤；兩個頁面（報價頁、歷史價頁）同值，同一資料商" if MKT_OLD else "共用資料檔單一來源，非交易所原始資料"), "", N2)
inp("dl_unaff", "ZS 未受干擾價格（2026-11-20 收盤；Derived）", "US$", None, 194.34, None, "Derived", "facts_zscaler.csv：併購隱含價 260.41 ÷ 1.34（溢價約 34%）反推，ZS 8-K 附件 99.1（accession 0001193125-26-471211）", "溢價為四捨五入，誤差約 ±0.5；未取得 11-20 原始收盤", INC_DEAL, N2)
inp("dl_crwd_tp", ("CRWD 個股模型 v0.2.2 加權目標價（獨立經營口徑；本欄為 v0.2.2 讀數，已過時；現行 v0.2.3 為 66.23，全批更新時改）" if MKT_OLD else "CRWD 個股模型現行成品加權目標價（獨立經營口徑；建置時讀 " + CRWD_FILE + " Val 頁，不寫死）"), "US$", None, CRWD_TP, None, "Derived", ("software_ai/crowdstrike/dist/_待刪除/20261124_CrowdStrike個股模型_v0.2.2.xlsx（該檔已移入 _待刪除；已過時，現行 v0.2.3 為 66.23，全批更新時改），Val 頁「目標價（DCF 與 Comparable 加權）」（現價 226.61，上檔 −72.9%）" if MKT_OLD else "software_ai/crowdstrike/dist/" + CRWD_FILE + "，Val 頁「目標價（DCF 與 Comparable 加權）」（該檔現價 " + f"{CRWD_PX_AT:.2f}" + "，上檔 " + f"{CRWD_UP:+.1%}" + "）；建置時讀取"), "本模型內他公司輸出，非市場資料；CRWD 模型由 AI 軟體應用另一版本維護，改版時須重讀（重建本模型即重讀）", "", N2)
inp("dl_fee", "ZS 付 CRWD 終止費（特定情形）", "US$M", None, 1400, None, "Verified", SRC["DEAL2"], "合併協議全文（附件 2.1，https://www.sec.gov/Archives/edgar/data/1713683/000119312526471211/d115803dex21.htm ）第 11.04(b) 條：終止費只有 Zscaler 付給 CrowdStrike 一種；反壟斷不過或期限屆滿，CrowdStrike 都沒有約定費用，Zscaler 股東沒有補償。公司預期 CrowdStrike FY2028 下半年（約 2027 年 8 月至 2028 年 1 月）交割；外部期限 2027-11-23（反壟斷條件未滿足時自動延至 2028-02-23；美國政府停擺另逐日延長，合計最多 60 天）", INC_DEAL, N0)
inp("dl_p", "併購交割機率（只用於併購加權對照）", "%", 0.80, 0.90, 0.95, "Assumed", "參考 2026-12-18 現價對換股價值折讓約 2%：市價隱含約九成；沒有監管審查結果或股東表決可佐證", "區間 80%–95%；只影響 Val 頁併購加權對照，不影響加權目標價，所以 Sens 案的目標價不變", "", PCT)
inp("dl_csh", "CRWD 流通股數（2026-11-19，10-Q 封面）", "百萬股", None, 1030.596521, None, "Verified", "CrowdStrike 10-Q（季度截至 2026-10-31；accession 0001535527-26-000038）封面；同 software_ai/crowdstrike/data/inputs/in.csv 的 sh_out", "算 20% 發行上限用；只作對照，不進模型", "", "#,##0.0")

# ====================================================================== 歷史（Hist 頁）
# 鍵: (項目, 單位, {年: 值}, 標記, 來源縮寫, 誘因)
SRCY = {2022: "R23Q4", 2023: "R24Q4", 2024: "R25Q4", 2025: "R26Q4", 2026: "R26Q4"}
HIST = [
 ("rev", "營收（單一營收線）", "US$M", {2022: 1090.946, 2023: 1616.952, 2024: 2167.771, 2025: 2673.115, 2026: 3352.523}, "Verified", "R26Q4", ""),
 ("cogs", "營業成本", "US$M", {2022: 242.282, 2023: 362.832, 2024: 477.129, 2025: 618.178, 2026: 777.629}, "Verified", "R26Q4", ""),
 ("opex", "營業費用", "US$M", {2022: 1176.093, 2023: 1488.743, 2024: 1812.119, 2025: 2183.397, 2026: 2708.161}, "Verified", "R26Q4", "FY2023 含 restructuring 7.6"),
 ("ebit", "GAAP 營業利益（損失）", "US$M", {2022: -327.429, 2023: -234.623, 2024: -121.477, 2025: -128.460, 2026: -133.267}, "Verified", "R26Q4", ""),
 ("oth", "利息收入、利息費用與其他淨額", "US$M", {2024: 92.248, 2025: 110.169, 2026: 116.128}, "Derived", "R26Q4", "利息收入 109.130／125.364／136.132，利息費用 −13.132／−9.522／−11.794，其他 −3.750／−5.673／−8.210（損益表相加）"),
 ("pti", "GAAP 稅前利益（損失）", "US$M", {2024: -29.229, 2025: -18.291, 2026: -17.139}, "Verified", "R26Q4", ""),
 ("tax", "所得稅費用", "US$M", {2024: 28.477, 2025: 23.187, 2026: 46.040}, "Verified", "R26Q4", ""),
 ("ni", "GAAP 淨利（損失）", "US$M", {2022: -390.278, 2023: -202.335, 2024: -57.706, 2025: -41.478, 2026: -63.179}, "Verified", "R26Q4", ""),
 ("eps", "GAAP 每股淨損（基本＝稀釋）", "US$", {2024: -0.39, 2025: -0.27, 2026: -0.39}, "Verified", "R26Q4", ""),
 ("shdil", "GAAP 加權平均股數（基本＝稀釋）", "百萬股", {2024: 149.586, 2025: 154.404, 2026: 160.219}, "Verified", "R26Q4", ""),
 ("ngebit", "Non-GAAP 營業利益", "US$M", {2022: 111.601, 2023: 240.816, 2024: 442.247, 2025: 580.131, 2026: 767.109}, "Interested-party", "R26Q4", INC_CO),
 ("ngni", "Non-GAAP 淨利", "US$M", {2024: 414.575, 2025: 534.836, 2026: 704.210}, "Interested-party", "R26Q4", INC_CO),
 ("ngeps", "Non-GAAP 稀釋 EPS", "US$", {2024: 2.60, 2025: 3.28, 2026: 4.21}, "Interested-party", "R26Q4", INC_CO),
 ("sbc", "SBC 及相關雇主薪資稅（調節項）", "US$M", {2022: 430.020, 2023: 457.815, 2024: 549.100, 2025: 685.534, 2026: 841.648}, "Interested-party", "R26Q4", INC_CO),
 ("sbcnc", "股票薪酬費用（現金流量表，非現金；不含雇主薪資稅）", "US$M", {2022: 409.562, 2023: 444.834, 2024: 527.676, 2025: 661.350, 2026: 821.923}, "Verified", "R26Q4", "FY2022、FY2023 取自 FY2023、FY2024 Q4 新聞稿現金流量表（accession 0001713683-23-000099、0001713683-24-000097）；FY2024–FY2026 取自 FY2026 Q4 新聞稿與 FY2024 Q4 新聞稿"),
 ("amort", "收購無形資產攤銷", "US$M", {2023: 11.060, 2024: 14.624, 2025: 16.820, 2026: 43.468}, "Interested-party", "R26Q4", INC_CO),
 ("amq4", "收購無形資產攤銷 Q4", "US$M", {2026: 12.280}, "Interested-party", "R26Q4", INC_CO),
 ("rst", "Restructuring and other charges（調節項）", "US$M", {2023: 7.600, 2025: 4.921, 2026: 10.260}, "Interested-party", "R26Q4", INC_CO),
 ("acq", "Acquisition-related expenses（調節項）", "US$M", {2025: 1.316, 2026: 5.000}, "Interested-party", "R26Q4", INC_CO),
 ("dep", "折舊與攤銷（不含收購無形資產；現金流量表）", "US$M", {2023: 55.756, 2024: 66.308, 2025: 104.361, 2026: 148.544}, "Verified", "R26Q4", ""),
 ("cx", "購置不動產設備及其他資產（資本支出）", "US$M", {2022: 69.296, 2023: 97.197, 2024: 144.588, 2025: 164.252, 2026: 277.304}, "Verified", "R26Q4", ""),
 ("csw", "資本化內部使用軟體", "US$M", {2022: 21.284, 2023: 31.527, 2024: 50.308, 2025: 81.508, 2026: 73.207}, "Verified", "R26Q4", ""),
 ("ocf", "營業活動現金流", "US$M", {2022: 321.912, 2023: 462.343, 2024: 779.846, 2025: 972.453, 2026: 1129.654}, "Verified", "R26Q4", ""),
 ("fcf", "自由現金流（OCF − 資本支出 − 資本化軟體；公司定義）", "US$M", {2022: 231.332, 2023: 333.619, 2024: 584.950, 2025: 726.693, 2026: 779.143}, "Interested-party", "R26Q4", INC_CO),
 ("cash", "現金及約當現金（年底）", "US$M", {2022: 1013.210, 2023: 1262.206, 2024: 1423.080, 2025: 2389.023, 2026: 928.354}, "Verified", "R26Q4", ""),
 ("sti", "短期投資（年底）", "US$M", {2022: 718.129, 2023: 838.026, 2024: 986.574, 2025: 1183.386, 2026: 2545.797}, "Verified", "R26Q4", "無長期投資科目"),
 ("convb", "可轉換票據帳面（年底；FY2024 為 2025 Notes，FY2025 起為 2028 Notes）", "US$M", {2024: 1142.275, 2025: 1700.727, 2026: 1696.355}, "Verified", "R26Q4", ""),
 ("dr", "總遞延收入（年底）", "US$M", {2023: 1439.676, 2024: 1894.974, 2025: 2468.026, 2026: 2925.773}, "Verified", "R26Q4", ""),
 ("intang", "收購無形資產淨額（年底）", "US$M", {2025: 47.323, 2026: 214.355}, "Verified", "R26Q4", ""),
 ("arr", "ARR（年底）", "US$B", {2024: 2.471, 2025: 3.015, 2026: 3.771}, "Interested-party", "R26Q4", "公司自訂 KPI，無第三方查核；FY2024 為 Derived（FY2025 ARR 3,015 ÷ 1.22；年增 22% 為四捨五入，誤差約 ±0.012）；FY2026 含 Red Canary 141（2025-08-01 併入）"),
 ("geo_us", "營收：美國", "US$M", {2024: 1092.304, 2025: 1359.325, 2026: 1791.807}, "Verified", "K26", ""),
 ("geo_emea", "營收：EMEA", "US$M", {2024: 672.421, 2025: 792.823, 2026: 923.395}, "Verified", "K26", ""),
 ("geo_apac", "營收：亞太", "US$M", {2024: 327.816, 2025: 423.811, 2026: 519.189}, "Verified", "K26", ""),
 ("geo_oth", "營收：其他", "US$M", {2024: 75.230, 2025: 97.156, 2026: 118.132}, "Verified", "K26", ""),
 ("cust", "客戶數（約）", "家", {2024: 8650, 2025: 9400, 2026: 11000}, "Verified", "K26", ""),
]
EXTRA_HIST = [
 ("cashinv", "現金與短期投資（年底）", "US$M", {2025: "=h_cash_25+h_sti_25", 2026: "=h_cash_26+h_sti_26"}, "Derived", "公式", ""),
 ("kc", "營收轉換率（營收 ÷ 年初年末 ARR 平均 × 1,000）", "x", {2025: "=h_rev_25/((h_arr_24+h_arr_25)/2*1000)", 2026: "=h_rev_26/((h_arr_25+h_arr_26)/2*1000)"}, "Derived", "公式", "FY2025 的 ARR 平均含 Derived 的 FY2024 ARR"),
 ("chkgeo", "檢查：地理合計 − 營收", "US$M", {2024: "=h_geo_us_24+h_geo_emea_24+h_geo_apac_24+h_geo_oth_24-h_rev_24", 2025: "=h_geo_us_25+h_geo_emea_25+h_geo_apac_25+h_geo_oth_25-h_rev_25", 2026: "=h_geo_us_26+h_geo_emea_26+h_geo_apac_26+h_geo_oth_26-h_rev_26"}, "Derived", "公式", "應為 0"),
 ("chkebit", "檢查：營收 − 營業成本 − 營業費用 − GAAP 營業利益", "US$M", {2022: "=h_rev_22-h_cogs_22-h_opex_22-h_ebit_22", 2023: "=h_rev_23-h_cogs_23-h_opex_23-h_ebit_23", 2024: "=h_rev_24-h_cogs_24-h_opex_24-h_ebit_24", 2025: "=h_rev_25-h_cogs_25-h_opex_25-h_ebit_25", 2026: "=h_rev_26-h_cogs_26-h_opex_26-h_ebit_26"}, "Derived", "公式", "應為 0（四捨五入至 0.001）"),
 ("chkpti", "檢查：GAAP 營業利益 ＋ 利息與其他淨額 − 稅前", "US$M", {2024: "=h_ebit_24+h_oth_24-h_pti_24", 2025: "=h_ebit_25+h_oth_25-h_pti_25", 2026: "=h_ebit_26+h_oth_26-h_pti_26"}, "Derived", "公式", "應為 0"),
 ("chkng", "檢查：GAAP 營業利益 ＋ SBC ＋ 攤銷 ＋ 重組 ＋ 併購費用 − Non-GAAP 營業利益", "US$M", {2024: "=h_ebit_24+h_sbc_24+h_amort_24-h_ngebit_24", 2025: "=h_ebit_25+h_sbc_25+h_amort_25+h_rst_25+h_acq_25-h_ngebit_25", 2026: "=h_ebit_26+h_sbc_26+h_amort_26+h_rst_26+h_acq_26-h_ngebit_26"}, "Derived", "公式", "應為 0（FY2024 無重組與併購費用）"),
 ("chkfcf", "檢查：OCF − 資本支出 − 資本化軟體 − 公司揭露 FCF", "US$M", {2022: "=h_ocf_22-h_cx_22-h_csw_22-h_fcf_22", 2023: "=h_ocf_23-h_cx_23-h_csw_23-h_fcf_23", 2024: "=h_ocf_24-h_cx_24-h_csw_24-h_fcf_24", 2025: "=h_ocf_25-h_cx_25-h_csw_25-h_fcf_25", 2026: "=h_ocf_26-h_cx_26-h_csw_26-h_fcf_26"}, "Derived", "公式", "應為 0"),
]
HROW = {k: 4 + i for i, (k, *_) in enumerate(HIST + EXTRA_HIST)}   # Hist 頁各鍵所在列（第 4 列起，一鍵一列）
Q1R = {}
QDATA = {  # 季度（FY2026 Q1–Q4）
 "rev": (788.112, 815.751, 850.475, 898.185), "gp": (603.359, 624.491, 657.823, 689.221), "ebit": (-36.362, -51.773, -29.640, -15.492),
 "ngebit": (171.856, 180.966, 195.849, 218.438), "sbc": (193.761, 220.413, 212.266, 215.208), "ocf": (448.280, 204.073, 198.016, 279.285),
 "arr": (3.204, 3.359, 3.525, 3.771), "arr0": 3.015,
}
QSRC = ("ZS 各季財報新聞稿 8-K 附件 99.1：Q1 " + SRC["R26Q1"] + "；Q2 " + SRC["R26Q2"] + "；Q3 " + SRC["R26Q3"] + "；Q4 " + SRC["R26Q4"])
TKT = ["Luna", "Terra", "Sol", "Astra"]
def tkv(name):
    return TK["items"][name]["values"]

# ====================================================================== 工作表與寫入輔助
def fmt_cell(c, f):
    if f: c.number_format = f
def bname(wb, name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

def build(ov=None, sens=None, fp=None, rec_tp=None, build_id="BUILD"):
    """建一本活頁簿。ov＝覆寫 In 基準值（Sens 整本重算用）；sens＝敏感度結果（成品用）；fp／rec_tp＝記錄的指紋與基準加權目標價。"""
    ov = ov or {}
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    names = ["README", "In", "Q", "Hist", "TK", "PL", "PL_A", "PL_C", "Val", "RevDCF", "Recon", "Sens", "RelHist", "Sources"]
    S = {n: wb.create_sheet(n) for n in names}
    # ---------------- In
    ws = S["In"]
    ws["A1"] = "In — 輸入（藍字；基準欄 E 進主模型；D 敏感度低、F 敏感度高，只用於 Sens 頁，不進目標價）"
    ws["A2"] = "研究包：software_ai/zscaler/data/（research_zscaler.md、facts_zscaler.csv）；每列單一主要標記（Verified／Interested-party／Analogy／Assumed／Derived）；本版未做先驗（工作單 G11 第 1 條沿用 G 節：先驗跳過）。"
    for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "說明", "來源誘因（Interested-party 列；混合來源列寫其他欄位）"]):
        c = ws.cell(3, j + 1, h); c.font = BOLD
    r = 4; INROW = {}
    for it in IN:
        if it[0] == "sec":
            ws.cell(r, 1, it[1]).font = BOLD; r += 1; continue
        k, item, unit, lo, base, hi, tag, src, note, inc, f = it
        INROW[k] = r
        ws.cell(r, 1, k); ws.cell(r, 2, item); ws.cell(r, 3, unit)
        b = ov.get(k, base)
        for col, v in ((4, lo), (5, b), (6, hi)):
            if v is None: continue
            if isinstance(v, str) and "{HR_" in v: v = re.sub(r"\{HR_(\w+)\}", lambda m: str(HROW[m.group(1)]), v)
            c = ws.cell(r, col, v); c.font = BLUE; fmt_cell(c, f)
        ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, note); ws.cell(r, 10, inc)
        if tag == "Assumed" and k in ("w_dcf", "tp_wA", "tp_wB", "tp_wC"): ws.cell(r, 5).fill = YELLOW
        r += 1
    for k, rr in INROW.items(): bname(wb, k, f"In!$E${rr}")
    # 情境驅動對照
    r += 1; ws.cell(r, 1, "J. 情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    for j, h in enumerate(["鍵", "項目", "單位", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）"]): ws.cell(r, j + 1, h).font = BOLD
    ws.cell(r, 8, "說明").font = BOLD
    r += 1
    for k, item, unit, trip, why in [
        ("n32", "受保護代理單位數 FY2032", "個", ("n32_A", "n32_B", "n32_C"), "引用 In 頁 n32_A／n32_B／n32_C；分化依據：非人類流量是否被另行計價（unit_economics P_n32 區間 0.20–3.00），無直接量測，Assumed"),
        ("m32", "模組加購 FY2032", "%", ("m32_A", "m32_B", "m32_C"), "引用 In 頁 m32_A／m32_B／m32_C；分化依據：Zero Trust 平台化加購（P_m32 區間 3–25%）"),
        ("e32", "AI 原生競爭價格侵蝕 FY2032", "%", ("e32_A", "e32_B", "e32_C"), "引用 In 頁 e32_A／e32_B／e32_C；分化依據：基礎零信任功能是否被大平台捆綁（P_e32 區間 0–15%）"),
        ("k32", "AI 資安分析次數 FY2032", "次/年", ("k32_A", "k32_B", "k32_C"), "引用 In 頁 k32_A／k32_B／k32_C；分化依據：代理活動量（影響推論成本，方向與營收增量同向）"),
        ("scn_w", "情境權重", "%", ("tp_wA", "tp_wB", "tp_wC"), "引用 In 頁 tp_wA／tp_wB／tp_wC；情境名稱依 AI 對資安單位經濟的方向，不暗示機率；單位數成長（gu_27、gu_32）與轉換率三情境相同：無機制與證據支持分化，寫明不分化")]:
        ws.cell(r, 1, k); ws.cell(r, 2, item); ws.cell(r, 3, unit)
        for j, kk in enumerate(trip): ws.cell(r, 4 + j, f"=E{INROW[kk]}")
        ws.cell(r, 8, why); r += 1
    for col, w in zip("ABCDEFGHIJ", (14, 52, 10, 11, 12, 11, 16, 60, 70, 40)): ws.column_dimensions[col].width = w
    global INLAST
    INLAST = r
    # ---------------- Hist
    wh = S["Hist"]
    wh["A1"] = "Hist — 歷史財務（US$M，會計年度 8 月 1 日至翌年 7 月 31 日）；公式只引用本頁儲存格（定義名稱 h_<鍵>_<年>）"
    for j, h in enumerate(["鍵", "項目", "單位", "FY2022", "FY2023", "FY2024", "FY2025", "FY2026", "標記", "來源", "來源誘因"]): wh.cell(3, j + 1, h).font = BOLD
    r = 4
    for k, item, unit, vals, tag, src, inc in HIST + EXTRA_HIST:
        wh.cell(r, 1, k); wh.cell(r, 2, item); wh.cell(r, 3, unit)
        for y, v in vals.items():
            c = wh[f"{HC[y]}{r}"]; c.value = v; c.font = BLUE if not (isinstance(v, str) and v.startswith("=")) else Font(color="000000")
            c.number_format = "#,##0.0##"
            bname(wb, f"h_{k}_{str(y)[2:]}", f"Hist!${HC[y]}${r}")
        wh.cell(r, 9, tag)
        wh.cell(r, 10, SRC.get(src, src) + ("；FY2022–FY2025 各欄取自各年 Q4 新聞稿（逐列出處見 facts_zscaler.csv）" if src == "R26Q4" else ""))
        wh.cell(r, 11, inc); r += 1
    wh.cell(r, 1, "arravg"); wh.cell(r, 2, "FY2026 ARR 四季平均（各季期初期末平均的四季平均；展示）"); wh.cell(r, 3, "US$B")
    wh[f"H{r}"] = "=AVERAGE(Q!C13:F13)"; bname(wb, "h_arravg_26", f"Hist!$H${r}")
    wh.cell(r, 9, "Derived"); wh.cell(r, 10, "Q 頁 ARR 各季平均"); r += 1
    wh.cell(r, 1, "kq"); wh.cell(r, 2, "FY2026 營收 ÷ ARR 四季平均 ×1,000（展示；與年初年末平均口徑不同）"); wh.cell(r, 3, "x")
    wh[f"H{r}"] = "=h_rev_26/(h_arravg_26*1000)"; wh[f"H{r}"].number_format = "0.000"; wh.cell(r, 9, "Derived"); wh.cell(r, 10, "上列相除"); r += 1
    for col, w in zip("ABCDEFGHIJK", (10, 52, 8, 11, 11, 11, 11, 11, 16, 90, 40)): wh.column_dimensions[col].width = w
    # ---------------- Q（FY2026 四季）
    wq = S["Q"]
    wq["A1"] = "Q — FY2026 四季（Q1＝2025-08 至 2025-10；Q4＝2026-05 至 2026-07）；營收線對帳（最近四季）"
    hdrs = ["項目", "單位", "Q1", "Q2", "Q3", "Q4", "四季合計", "FY2026 全年", "合計−全年", "標記", "來源", "來源誘因"]
    for j, h in enumerate(hdrs): wq.cell(3, j + 1, h).font = BOLD
    def qrow(r, label, unit, vals, fy, tag, src, inc="", fmtq="#,##0.0"):
        wq.cell(r, 1, label); wq.cell(r, 2, unit)
        for j, v in enumerate(vals): c = wq.cell(r, 3 + j, v); c.font = BLUE; c.number_format = fmtq
        wq.cell(r, 7, f"=SUM(C{r}:F{r})").number_format = fmtq
        if fy is not None: wq.cell(r, 8, fy).number_format = fmtq; wq.cell(r, 9, f"=G{r}-H{r}").number_format = "0.000"
        wq.cell(r, 10, tag); wq.cell(r, 11, src); wq.cell(r, 12, inc)
    qrow(4, "營收（單一營收線；公司揭露）", "US$M", QDATA["rev"], "=h_rev_26", "Verified", QSRC)
    qrow(5, "毛利（GAAP）", "US$M", QDATA["gp"], "=h_rev_26-h_cogs_26", "Verified", QSRC)
    qrow(6, "GAAP 營業利益（損失）", "US$M", QDATA["ebit"], "=h_ebit_26", "Verified", QSRC)
    qrow(7, "Non-GAAP 營業利益", "US$M", QDATA["ngebit"], "=h_ngebit_26", "Interested-party", QSRC, INC_CO)
    qrow(8, "SBC 及相關雇主薪資稅", "US$M", QDATA["sbc"], "=h_sbc_26", "Interested-party", QSRC, INC_CO)
    qrow(9, "營業活動現金流", "US$M", QDATA["ocf"], "=h_ocf_26", "Verified", QSRC)
    wq.cell(10, 1, "ARR（期末）"); wq.cell(10, 2, "US$B")
    for j, v in enumerate(QDATA["arr"]): c = wq.cell(10, 3 + j, v); c.font = BLUE; c.number_format = "0.000"
    wq.cell(10, 10, "Interested-party"); wq.cell(10, 11, QSRC); wq.cell(10, 12, "公司自訂 KPI，無第三方查核；Q1 起含 Red Canary（2025-08-01）")
    wq.cell(11, 1, "ARR 期初（Q0＝FY2025 年底）"); wq.cell(11, 2, "US$B"); wq["C11"] = QDATA["arr0"]; wq["C11"].font = BLUE
    wq["D11"] = "=C10"; wq["E11"] = "=D10"; wq["F11"] = "=E10"
    for c_ in "CDEF": wq[f"{c_}11"].number_format = "0.000"
    wq.cell(11, 10, "Interested-party"); wq.cell(11, 11, SRC["R25Q4"]); wq.cell(11, 12, "公司自訂 KPI")
    wq.cell(12, 1, "淨新增 ARR（期末 − 期初）"); wq.cell(12, 2, "US$B")
    for j in range(4): wq[f"{CL(3+j)}12"] = f"={CL(3+j)}10-{CL(3+j)}11"; wq[f"{CL(3+j)}12"].number_format = "0.000"
    wq["G12"] = "=SUM(C12:F12)"; wq["H12"] = "=h_arr_26-h_arr_25"; wq["I12"] = "=G12-H12"
    for c_ in "GHI": wq[f"{c_}12"].number_format = "0.000"
    wq.cell(12, 10, "Derived"); wq.cell(12, 11, "上列相減；公司揭露 Q2 155.5、Q3 166、Q4 246（含 Red Canary；Q1 含併入）")
    wq.cell(13, 1, "ARR 各季平均（期初期末平均）"); wq.cell(13, 2, "US$B")
    for j in range(4): wq[f"{CL(3+j)}13"] = f"=AVERAGE({CL(3+j)}10,{CL(3+j)}11)"; wq[f"{CL(3+j)}13"].number_format = "0.000"
    wq["G13"] = "=AVERAGE(C13:F13)"; wq["G13"].number_format = "0.000"; wq.cell(13, 10, "Derived"); wq.cell(13, 11, "上列相加除以二")
    wq.cell(14, 1, "檢查：四季合計與全年差（營收、毛利、GAAP 營業利益、Non-GAAP 營業利益、SBC、OCF）")
    for j, rr in enumerate((4, 5, 6, 7, 8, 9)): wq.cell(14, 3 + j, f"=I{rr}").number_format = "0.000"
    wq.cell(14, 10, "Derived"); wq.cell(14, 11, "上方各列「合計−全年」；四捨五入至 0.001 百萬")
    if Q1ON:
        # FY2027 Q1（2026-08-01 至 2026-10-31；10-Q，2026-12-02）與 TTM（G14 第 2 節第 5 點、G10 做法；評價日仍為 2026-07-31）
        global Q1R
        Q1R = {}
        wq.cell(16, 1, "FY2027 Q1（2026-08 至 2026-10；10-Q 2026-12-02，Verified 為主）與最近四季 TTM（FY2026 Q2–Q4 加 FY2027 Q1）").font = BOLD
        for j, h in enumerate(["項目", "單位", "FY2027 Q1", "FY2026 Q1（上年同期）", "年增", "FY2026 全年", "TTM（全年 − 上年同期 + Q1）", None, None, "標記", "來源", "來源誘因"]):
            if h: wq.cell(17, j + 1, h).font = BOLD
        QS = SRC["Q27Q1"]
        def q1row(key, label, unit, q1, prev, fy, tag, src, inc="", fmtq="#,##0.0", prevblue=False):
            r = 18 + len(Q1R); Q1R[key] = r
            wq.cell(r, 1, label); wq.cell(r, 2, unit)
            c = wq.cell(r, 3, q1); c.number_format = fmtq
            if not (isinstance(q1, str) and q1.startswith("=")): c.font = BLUE
            if prev is not None:
                d = wq.cell(r, 4, prev); d.number_format = fmtq
                if prevblue: d.font = BLUE
            if prev is not None and unit not in ("%",) and key not in ("chk_is", "chk_ng", "lit", "ebit"): wq.cell(r, 5, f"=C{r}/D{r}-1").number_format = "+0.0%;-0.0%"
            if fy is not None:
                wq.cell(r, 6, fy).number_format = fmtq
                if prev is not None and unit not in ("%", "US$B"): wq.cell(r, 7, f"=F{r}-D{r}+C{r}").number_format = fmtq
            wq.cell(r, 10, tag); wq.cell(r, 11, src); wq.cell(r, 12, inc)
        q1row("rev", "營收（單一營收線）", "US$M", 949.326, "=C4", "=h_rev_26", "Verified", QS + "；損益表")
        q1row("cogs", "營業成本", "US$M", 217.592, 184.753, "=h_cogs_26", "Verified", QS + "；損益表", prevblue=True)
        q1row("opex", "營業費用", "US$M", 764.976, 639.721, "=h_opex_26", "Verified", QS + "；損益表", prevblue=True)
        q1row("ebit", "GAAP 營業利益（損失）", "US$M", -33.242, "=C6", "=h_ebit_26", "Verified", QS + "；損益表")
        q1row("chk_is", "檢查：營收 − 營業成本 − 營業費用 − GAAP 營業利益", "US$M", f"=C{18}-C{19}-C{20}-C{21}", f"=D{18}-D{19}-D{20}-D{21}", None, "Derived", "上列相減；應為 0（四捨五入至 0.001）", fmtq="0.000")
        q1row("ngebit", "Non-GAAP 營業利益", "US$M", 230.217, "=C7", "=h_ngebit_26", "Interested-party", QS + "；非 GAAP 調節表（MD&A）", INC_CO)
        q1row("sbc", "SBC 及相關雇主薪資稅（調節項）", "US$M", 237.884, "=C8", "=h_sbc_26", "Interested-party", QS + "；非 GAAP 調節表", INC_CO)
        q1row("sbcnc", "SBC 費用（現金流量表；不含雇主薪資稅）", "US$M", 233.086, 188.593, "=h_sbcnc_26", "Verified", QS + "；現金流量表（Note 12 同值）", "", prevblue=True)
        q1row("amort", "收購無形資產攤銷", "US$M", 12.604, 8.633, "=h_amort_26", "Verified", QS + "；現金流量表", "", "#,##0.000", prevblue=True)
        q1row("rst", "Restructuring and other charges（調節項；不含重組相關 SBC 6.1）", "US$M", 12.881, 4.741, "=h_rst_26", "Interested-party", QS + "；非 GAAP 調節表；Note 9 合計 19.0（含 SBC 6.1）", INC_CO, "#,##0.000", prevblue=True)
        q1row("acq", "Acquisition-related expenses（調節項）", "US$M", 0.0, 1.083, "=h_acq_26", "Interested-party", QS + "；非 GAAP 調節表", INC_CO, "#,##0.000", prevblue=True)
        q1row("lit", "Litigation-related expenses（調節項；FY2026 無）", "US$M", 0.090, 0.0, None, "Interested-party", QS + "；非 GAAP 調節表", INC_CO, "#,##0.000", prevblue=True)
        q1row("chk_ng", "檢查：GAAP 營業利益 ＋ SBC ＋ 攤銷 ＋ 重組 ＋ 併購 ＋ 訴訟 − Non-GAAP 營業利益", "US$M", "=C{ebit}+C{sbc}+C{amort}+C{rst}+C{acq}+C{lit}-C{ngebit}".format(**Q1R), "=D{ebit}+D{sbc}+D{amort}+D{rst}+D{acq}+D{lit}-D{ngebit}".format(**Q1R), None, "Derived", "上列；應為 0", fmtq="0.000")
        q1row("ocf", "營業活動現金流", "US$M", 541.043, "=C9", "=h_ocf_26", "Verified", QS + "；現金流量表")
        q1row("cx", "資本支出（含資本化內部使用軟體）", "US$M", 106.885 + 17.674, 17.311 + 17.673, "=h_cx_26+h_csw_26", "Verified", QS + "；現金流量表（106.885＋17.674）；上年同期 17.311＋17.673", "", prevblue=True)
        q1row("fcf", "自由現金流（OCF − 資本支出 − 資本化軟體；公司定義）", "US$M", f"=C{Q1R['ocf']}-C{Q1R['cx']}", f"=D{Q1R['ocf']}-D{Q1R['cx']}", "=h_fcf_26", "Interested-party", QS + "；調節表 416.484", INC_CO)
        q1row("dep", "折舊與攤銷（不含收購無形資產；現金流量表）", "US$M", 38.296, 32.651, "=h_dep_26", "Verified", QS + "；現金流量表；FY2027 起伺服器與網通設備耐用年限由 5 年改 6 年（Note 1）", "", "#,##0.000", prevblue=True)
        q1row("arr", "ARR（期末）", "US$B", 3.882, "=C10", "=h_arr_26", "Interested-party", QS + "；MD&A Key Business Metrics", "公司自訂 KPI，無第三方查核", "0.000")
        q1row("cashinv", "現金與短期投資（2026-10-31；評價日不動，只對照）", "US$M", 1195.326 + 2695.915, None, "=h_cashinv_26", "Verified", QS + "；資產負債表（1,195.326＋2,695.915）；FY2026 年底欄為 2026-07-31", "")
        q1row("conv", "可轉換票據帳面（2026-10-31；本金仍 1,725）", "US$M", 1696.705, None, "=h_convb_26", "Verified", QS + "；資產負債表", "")
        q1row("sbcr", "SBC 費用（現金流量表口徑）占營收", "%", f"=C{Q1R['sbcnc']}/C{Q1R['rev']}", f"=D{Q1R['sbcnc']}/D{Q1R['rev']}", f"=F{Q1R['sbcnc']}/F{Q1R['rev']}", "Derived", "上列相除", fmtq="0.0%")
        wq.cell(Q1R["sbcr"], 7, f"=G{Q1R['sbcnc']}/G{Q1R['rev']}").number_format = "0.0%"
        q1row("sbcr2", "SBC 及相關雇主薪資稅（調節表口徑）占營收", "%", f"=C{Q1R['sbc']}/C{Q1R['rev']}", f"=D{Q1R['sbc']}/D{Q1R['rev']}", f"=F{Q1R['sbc']}/F{Q1R['rev']}", "Derived", "上列相除", fmtq="0.0%")
        wq.cell(Q1R["sbcr2"], 7, f"=G{Q1R['sbc']}/G{Q1R['rev']}").number_format = "0.0%"
        q1row("ptr", "雇主薪資稅與調節差額占營收（調節表 SBC 減現金流量表 SBC；量測，不入模型）", "%", f"=(C{Q1R['sbc']}-C{Q1R['sbcnc']})/C{Q1R['rev']}", f"=(D{Q1R['sbc']}-D{Q1R['sbcnc']})/D{Q1R['rev']}", f"=(F{Q1R['sbc']}-F{Q1R['sbcnc']})/F{Q1R['rev']}", "Derived", "上列；G14 口徑統一量測（雇主薪資稅是現金支出，本版未另設費用列）", fmtq="0.00%")
        wq.cell(Q1R["ptr"], 7, f"=(G{Q1R['sbc']}-G{Q1R['sbcnc']})/G{Q1R['rev']}").number_format = "0.00%"
        q1row("ngm", "Non-GAAP 營業利益率", "%", f"=C{Q1R['ngebit']}/C{Q1R['rev']}", f"=D{Q1R['ngebit']}/D{Q1R['rev']}", f"=F{Q1R['ngebit']}/F{Q1R['rev']}", "Derived", "上列相除", fmtq="0.0%")
        wq.cell(Q1R["ngm"], 7, f"=G{Q1R['ngebit']}/G{Q1R['rev']}").number_format = "0.0%"
        q1row("fcfr", "自由現金流率", "%", f"=C{Q1R['fcf']}/C{Q1R['rev']}", f"=D{Q1R['fcf']}/D{Q1R['rev']}", f"=F{Q1R['fcf']}/F{Q1R['rev']}", "Derived", "上列相除（Q1 含 ESPP 與收款季節性，FY2026 Q1 52.4%）", fmtq="0.0%")
        wq.cell(Q1R["fcfr"], 7, f"=G{Q1R['fcf']}/G{Q1R['rev']}").number_format = "0.0%"
        bname(wb, "q1_amort", f"Q!$C${Q1R['amort']}")
        bname(wb, "q1_rev", f"Q!$C${Q1R['rev']}"); bname(wb, "ttm_rev", f"Q!$G${Q1R['rev']}")
    wq.column_dimensions["A"].width = 60
    # ---------------- TK（Tokenomics 快照）
    wt = S["TK"]
    src = TK["source"]
    wt["A1"] = f"TK — Tokenomics 快照 {src['version']}（commit {src['commit'][:10]}；擷取 {src['extractedAt']}；檔案 {src['file']}；讀自 software_ai/zscaler/data/tokenomics_snapshot_v22.0.json，不自行估 token 價格）"
    wt["A2"] = "推論成本只讀契約名稱 IF_PriceRef_<層級>（市場價）、IF_TaskSucc_<層級>、IF_TaskTok*；全成本 IF_FullCost_<層級>（GB300 基準）只作「模型商自己做這件事的成本下限」對照。"
    for j, h in enumerate(["項目", "契約名稱", "Luna（1）", "Terra（2）", "Sol（3）", "Astra（4）", "單位"]): wt.cell(3, j + 1, h).font = BOLD
    wt.cell(4, 1, "參考請求混合 $/M（市場價）"); wt.cell(4, 2, "IF_PriceRef_<層級>"); wt.cell(4, 7, "US$/百萬 token")
    wt.cell(5, 1, "成功率 p（任務 3）"); wt.cell(5, 2, "IF_TaskSucc_<層級>[3]"); wt.cell(5, 7, "比例")
    wt.cell(6, 1, "全成本 $/M（GB300 基準；對照下限）"); wt.cell(6, 2, "IF_FullCost_<層級>"); wt.cell(6, 7, "US$/百萬 token")
    for j, t in enumerate(TKT):
        wt.cell(4, 3 + j, tkv(f"IF_PriceRef_{t}")); wt.cell(5, 3 + j, tkv(f"IF_TaskSucc_{t}")[2]); wt.cell(6, 3 + j, tkv(f"IF_FullCost_{t}")["GB300 NVL72"]["基準"])
    wt.cell(7, 1, "任務 3 每次嘗試 token 數（新鮮輸入＋快取輸入＋decode）"); wt.cell(7, 2, "IF_TaskTokFresh／Cached／Dec [3]")
    wt.cell(7, 3, tkv("IF_TaskTokFresh")[2] + tkv("IF_TaskTokCached")[2] + tkv("IF_TaskTokDec")[2]); wt.cell(7, 7, "token")
    wt.cell(8, 1, "每成功任務推論成本，市場價（FY2026 參考工作負載，未乘 ovh）"); wt.cell(8, 7, "US$/次")
    wt.cell(9, 1, "每成功任務推論成本，全成本對照（模型商自做的下限）"); wt.cell(9, 7, "US$/次")
    for j in range(4):
        L = CL(3 + j)
        wt[f"{L}8"] = f"=$C$7/1000000*{L}4/{L}5"; wt[f"{L}9"] = f"=$C$7/1000000*{L}6/{L}5"
    wt.cell(10, 1, "市場價 ÷ 全成本")
    for j in range(4): wt[f"{CL(3+j)}10"] = f"={CL(3+j)}8/{CL(3+j)}9"
    wt.cell(11, 1, "取用層級的每成功任務推論成本（市場價）"); wt["C11"] = "=INDEX(C8:F8,P_tier)"; wt.cell(11, 7, "US$/次")
    wt.cell(12, 1, "取用層級的全成本對照"); wt["C12"] = "=INDEX(C9:F9,P_tier)"; wt.cell(12, 7, "US$/次")
    wt.column_dimensions["A"].width = 60; wt.column_dimensions["B"].width = 30
    bname(wb, "tk_cps", "TK!$C$11")
    # ---------------- 情境頁
    RW = {}
    for sh, sc in (("PL", "B"), ("PL_A", "A"), ("PL_C", "C")):
        RW[sh] = scenario(wb, S[sh], sc)
    VR = valuation(wb, S, RW)
    global RW_REV, RW_RC
    RW_REV = revdcf(wb, S["RevDCF"], RW["PL"], VR, sens)
    RW_RC = recon(wb, S["Recon"], RW["PL"], VR)
    sensitivity(wb, S["Sens"], VR, sens, fp, rec_tp, build_id)
    readme(wb, S["README"], RW, VR, build_id, sens)
    relhist(wb, S["RelHist"])
    sources(S["Sources"])
    finalize(wb)
    wb._rw = RW; wb._vr = VR; wb._inrow = INROW
    return wb


def split_literals(f, maxlen=240):
    """Excel 公式內字串常值不得超過 255 字元：超過者拆段用 & 串接（工作單 G11 第 8 條）。"""
    out, i, n = [], 0, len(f)
    while i < n:
        ch = f[i]
        if ch != '"':
            out.append(ch); i += 1; continue
        j = i + 1; buf = []
        while j < n:
            if f[j] == '"':
                if j + 1 < n and f[j + 1] == '"': buf.append('""'); j += 2; continue
                break
            buf.append(f[j]); j += 1
        # buf 為元素清單（'""' 視為單一字元）
        segs, cur, cl = [], [], 0
        for e in buf:
            cur.append(e); cl += 1
            if cl >= maxlen: segs.append("".join(cur)); cur, cl = [], 0
        segs.append("".join(cur))
        out.append("&".join('"' + s + '"' for s in segs)); i = j + 1
    return "".join(out)

CELLLIKE = re.compile(r"^[A-Za-z]{1,3}\d+$"); RCLIKE = re.compile(r"^[RrCc]\d*$|^[RrCc]\d+[A-Za-z_]*$")

def finalize(wb):
    """Excel 相容：具名範圍不得像儲存格位址；公式內字串常值 ≤ 255 字元。"""
    bad = [n for n in wb.defined_names if CELLLIKE.match(n) or re.match(r"^[Rr]\d", n) or re.match(r"^[Cc]\d", n) or n in ("R", "r", "C", "c")]
    if bad: raise SystemExit(f"具名範圍不合 Excel 規則：{bad}")
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and '"' in c.value:
                    c.value = split_literals(c.value)


# ====================================================================== 情境頁
def scenario(wb, ws, sc):
    """寫一個情境（sc＝A／B／C）的完整損益、現金流、DCF。回傳 {key: 列}。"""
    ws["A1"] = f"{ws.title} — 情境 {sc}（{ {'A':'樂觀','B':'基準','C':'保守'}[sc] }）：命題模組（原型 P）→ 營收線 → 損益表 → 現金流 → DCF（US$M，會計年度 8 月 1 日至翌年 7 月 31 日）"
    ws["A2"] = "FY2024A–FY2026A＝實績（Hist 頁）；FY2027E–FY2032E＝預測；FY2033E–FY2037E（欄 L–P）＝延伸期（G13b，In 頁 ext_on；ext_on＝0 時仍照算但不進 EV）：營收年增由 FY2032 線性降到永續成長率 g，SBC 占營收由 FY2032 線性收斂到 In 頁 sbc_term。分化只在 AI 相關驅動（代理單位、模組加購、價格侵蝕、分析次數）；單位數成長與營收轉換率三情境相同。"
    spec = []
    def R(key, label, unit="US$M", h=None, f=None, fmt="#,##0.0", note="", e=None, bold=False, x=None):
        # x＝延伸期（FY2033–FY2037，欄 L..P）公式：None＝留白；"same"＝與明確期同式；字串＝專用公式（{k}＝延伸期第幾年 1..5）
        spec.append(dict(key=key, label=label, unit=unit, h=h, f=f, fmt=fmt, note=note, e=e, bold=bold, x=x))
    def HD(t): spec.append(dict(key=None, label=t, hdr=True))
    HD("年度")
    R("yr", "會計年度（FY，年底 7 月 31 日）", "年", [2024, 2025, 2026], None, "0", e=None, x="same")
    spec[-1]["fut"] = "yr"
    R("tt", "距 FY2026 年數", "年", ["=[yr]-2026"] * 3, "=[yr]-2026", "0", x="same")
    HD("一、營收線（官方：單一應報導分部、單一營收線；ARR 驅動）")
    R("rev", "合併營收", "US$M", ["=h_rev_24", "=h_rev_25", "=h_rev_26"], "=k_conv*[arravg]*1000", "#,##0.0", "預測＝營收轉換率 × 年初年末 ARR 平均（命題模組驅動）；延伸期＝前一年 ×（1＋年增），年增由 FY2032 線性降到 g", bold=True, x="=[rev-1]*(1+$K[yoy]+(g-$K[yoy])*{k}/5)")
    R("chk1", "檢查：營收 − ARR 年平均 × 轉換率", "US$M", None, "=[rev]-[arravg]*1000*k_conv", "0.0", "預測期恆等式；歷史期的轉換率實測值見 Hist 頁 kc 列")
    R("chk2", "檢查：地理合計（美國＋EMEA＋亞太＋其他）− 營收", "US$M", ["=h_chkgeo_24", "=h_chkgeo_25", "=h_chkgeo_26"], None, "0.0", "10-K 營收地理附註；預測期不拆地理")
    R("yoy", "年增率（營收）", "%", ["=[rev]/h_rev_23-1", "=[rev]/[rev-1]-1", "=[rev]/[rev-1]-1"], "=[rev]/[rev-1]-1", "0.0%", "延伸期（G13b）：FY2032 營收年增線性降到永續成長率 g（In 頁 g）", x="same")
    HD("二、命題模組 P：按防護範圍計價（ARR ＝ 受保護單位 × 每單位營收）")
    R("nn", "受保護代理單位數（每 1 個 AI 前單位）", "個", [None, None, "=P_n26"], "=P_n26+(n32_%s-P_n26)*[tt]/6" % sc, "0.000")
    R("mm", "模組加購 ÷ R0", "%", [None, None, "=P_m26"], "=P_m26+(m32_%s-P_m26)*[tt]/6" % sc, "0.0%")
    R("ee", "AI 原生競爭價格侵蝕", "%", [None, None, "=P_e26"], "=P_e26+(e32_%s-P_e26)*[tt]/6" % sc, "0.0%")
    R("kk", "AI 資安分析次數（每單位每年）", "次/年", [None, None, "=P_k26"], "=P_k26+(k32_%s-P_k26)*[tt]/6" % sc, "#,##0.0")
    R("R0", "AI 前單位營收 R0（＝1 × 模組數 × 每模組單價）", "US$", [None, None, "=P_mod*P_px"], "=P_mod*P_px", "#,##0.00")
    R("Rper", "每單位營收（R0 × (1 − 侵蝕 ＋ 加購 ＋ 代理單位數 × 代理單價比)）", "US$", [None, None, "=[R0]*(1-[ee]+[mm]+[nn]*P_rho)"], "=[R0]*(1-[ee]+[mm]+[nn]*P_rho)", "#,##0.00")
    R("gu", "受保護單位數年增", "%", None, "=gu_27+(gu_32-gu_27)*([yr]-2027)/5", "0.0%")
    R("U", "受保護單位數（百萬；由 FY2026 ARR 與 Assumed 每單位營收反推）", "百萬", [None, None, "=h_arr_26*1000/[Rper]"], "=[U-1]*(1+[gu])*(1-IF([yr]=2028,tail_dist,0))", "#,##0.0", "絕對值依賴 Assumed 的 R0，只用比例")
    R("ARR", "ARR（期末）", "US$B", ["=h_arr_24", "=h_arr_25", "=[U]*[Rper]/1000"], "=[U]*[Rper]/1000", "0.000", "FY2026 與公司揭露 3.771 的恆等式核對見檢查列", bold=True)
    R("arravg", "ARR 年初年末平均（認列營收的基礎）", "US$B", [None, "=(h_arr_24+h_arr_25)/2", "=(h_arr_25+h_arr_26)/2"], "=([ARR-1]+[ARR])/2", "0.000", "歷史與預測同口徑（年初年末平均）")
    R("chk4", "檢查：FY2026 ARR（U × 每單位營收）－公司揭露", "US$B", [None, None, "=[ARR]-h_arr_26"], None, "0.000")
    R("cps", "每次成功分析推論成本（市場價；含工作負載係數與年路徑）", "US$/次", [None, None, "=tk_cps*ovh"], "=tk_cps*ovh*((1+g_px)*(1+g_tok))^[tt]", "0.0000", "只讀 Tokenomics 快照（TK 頁）")
    R("incr_u", "每單位 AI 營收增量（相對 FY2026）", "US$", [None, None, "=0"], "=[R0]*(([nn]-$E[nn])*P_rho+([mm]-$E[mm]))", "#,##0.0000")
    R("eros_u", "每單位定價侵蝕（相對 FY2026）", "US$", [None, None, "=0"], "=[R0]*([ee]-$E[ee])", "#,##0.0000")
    R("dinf_u", "每單位推論成本增量（相對 FY2026）", "US$", [None, None, "=0"], "=[kk]*[cps]-$E[kk]*$E[cps]", "#,##0.0000")
    R("incr", "AI 營收增量（代理單位＋模組加購；相對 FY2026）", "US$M", [None, None, "=0"], "=[U]*[incr_u]", "#,##0.0")
    R("eros", "定價侵蝕（相對 FY2026）", "US$M", [None, None, "=0"], "=[U]*[eros_u]", "#,##0.0")
    R("dinf", "推論成本增量（市場價；相對 FY2026）", "US$M", [None, None, "=0"], "=[U]*[dinf_u]", "#,##0.0")
    R("ainet", "AI 淨效果（增量 − 侵蝕 − 推論成本）", "US$M", [None, None, "=0"], "=[incr]-[eros]-[dinf]", "#,##0.0", bold=True)
    R("infsh", "推論成本增量 ÷ 營業成本", "%", None, None, "0.000%")
    R("infsh2", "推論成本增量（全成本對照，模型商自做的下限）÷ 營業成本", "%", None, None, "0.000%", "以任務成本比例縮放，不另估 token 價格")
    R("be", "損益兩平所需代理單價 ÷ AI 前單價（反解）", "x", None, '=IF([nn]-$E[nn]<=0,"",(([eros_u]+[dinf_u])/[R0]-([mm]-$E[mm]))/([nn]-$E[nn]))', "0.000", "淨效果＝0 時的 P_rho；負值＝不需代理收入即為正")
    HD("三、損益鏈（Non-GAAP → GAAP）")
    R("nmeff", "核心 Non-GAAP 營業利益率（FY2026 起點＋每年改善）", "%", None, "=nm_0+nm_up*[tt]", "0.0%")
    R("ngcost", "Non-GAAP 營業成本與費用（(1 − 核心率) × (營收＋定價侵蝕) ＋ 推論成本增量）", "US$M", None, "=(1-[nmeff])*([rev]+[eros])+[dinf]", "#,##0.0", "價格侵蝕不減成本")
    R("ngebit", "Non-GAAP 營業利益", "US$M", ["=h_ngebit_24", "=h_ngebit_25", "=h_ngebit_26"], "=[rev]-[ngcost]", "#,##0.0", bold=True)
    R("ngm", "Non-GAAP 營業利益率", "%", ["=[ngebit]/[rev]"] * 3, "=[ngebit]/[rev]", "0.0%")
    R("sbcx", ("股票薪酬（SBC 及相關雇主薪資稅）" if SBC_RECON else "股票薪酬（SBC；現金流量表口徑，不含雇主薪資稅）"), "US$M", (["=h_sbc_24", "=h_sbc_25", "=h_sbc_26"] if SBC_RECON else ["=h_sbcnc_24", "=h_sbcnc_25", "=h_sbcnc_26"]), "=IF(sbc_reg=1,MAX(0,sbc_a+sbc_b*[rev]),[rev]*MAX(0,sbc_pct-sbc_dn*[tt]))", "#,##0.0", "延伸期＝SBC 占營收 × 營收" + ("" if SBC_RECON else "；G14 口徑統一：歷史列、明確期預測列與延伸期同為現金流量表口徑；雇主薪資稅另列於下一列（PL 頁雇主薪資稅，In 頁 ptax），不在本列"), x="=[sbcp]*[rev]")
    R("sbcp", ("股票薪酬（含雇主薪資稅）占營收" if SBC_RECON else "股票薪酬（現金流量表口徑）占營收"), "%", ["=[sbcx]/[rev]"] * 3, "=[sbcx]/[rev]", "0.0%", "延伸期（G13）：由 FY2032 占比線性收斂到 In 頁 sbc_term（sbc_conv＝1），sbc_conv＝0 時維持 FY2032 占比；FY2032 占比一律取該年實際算出的 SBC ÷ 營收（不論 sbc_reg）", x="=$K[sbcp]-sbc_conv*($K[sbcp]-sbc_term)*{k}/5")
    R("ptxx", "雇主薪資稅（現金支出；Non-GAAP 營業利益之外，GAAP EBIT 扣除）", "US$M", ["=h_sbc_24-h_sbcnc_24", "=h_sbc_25-h_sbcnc_25", "=h_sbc_26-h_sbcnc_26"], "=ptax*[rev]", "#,##0.0", "歷史＝調節表 SBC 減現金流量表 SBC（實績）；預測、延伸期＝ptax × 營收（In 頁 ptax；ptax＝0 即回到不扣的讀數）" + ("；前一版口徑（ZS_SBC=recon）已併入股票薪酬，本列為 0 不扣" if SBC_RECON else ""), x="same")
    R("bal", "收購無形資產餘額（年底）", "US$M", [None, "=h_intang_25", "=h_intang_26"], "=[bal-1]-[amortx]", "#,##0.0")
    R("amortx", "收購無形資產攤銷", "US$M", ["=h_amort_24", "=h_amort_25", "=h_amort_26"], "=MIN(amort_run,[bal-1])", "#,##0.0")
    R("acqx", "併購相關費用", "US$M", ["=0", "=h_acq_25", "=h_acq_26"], "=IF([yr]=2027,acq_27,IF([yr]=2028,acq_28,0))", "#,##0.0")
    R("rstx", "重組費用（Restructuring and other charges）", "US$M", ["=0", "=h_rst_25", "=h_rst_26"], "=IF([yr]=2027,rst_27,0)", "#,##0.0")
    R("ebitg", "GAAP EBIT（Non-GAAP 營業利益 − 股票薪酬 − 雇主薪資稅 − 攤銷 − 併購費用 − 重組）", "US$M", (["=[ngebit]-[sbcx]-[amortx]-[acqx]-[rstx]"] * 3 if SBC_RECON else ["=[ngebit]-h_sbc_24-[amortx]-[acqx]-[rstx]", "=[ngebit]-h_sbc_25-[amortx]-[acqx]-[rstx]", "=[ngebit]-h_sbc_26-[amortx]-[acqx]-[rstx]"]), "=[ngebit]-[sbcx]-[amortx]-[acqx]-[rstx]" + PTN, "#,##0.0", ("" if SBC_RECON else "歷史列：調節表 SBC 與相關雇主薪資稅（Hist 頁 sbc 列）用於與公司揭露 GAAP 營業利益逐格對得上（chk5＝0）；預測列與延伸期用現金流量表口徑 SBC，不含雇主薪資稅（G14）。") + "延伸期（G13b）：(終端年口徑利益率〔鎖在 FY2032，Assumed〕＋(1 − sbc_cash) × (FY2032 SBC 占營收 − 當年占比)) × 營收；不含收購無形資產攤銷與整合費用（FY2032 起餘額已攤完，不影響）", x="=([ebitnm]+(1-sbc_cash)*($K[sbcp]-[sbcp]))*[rev]")
    R("chk5", "檢查：GAAP EBIT 調節－公司揭露 GAAP 營業利益", "US$M", ["=[ebitg]-h_ebit_24", "=[ebitg]-h_ebit_25", "=[ebitg]-h_ebit_26"], None, "0.0", "整數四捨五入差")
    R("ebitnm", "終端年 EBIT 口徑利益率（(Non-GAAP 營業利益 − 股票薪酬 − 雇主薪資稅) ÷ 營收；排除收購無形資產攤銷與整合費用）", "%", ["=([ngebit]-[sbcx]" + PTN + ")/[rev]"] * 3, "=([ngebit]-[sbcx]" + PTN + ")/[rev]", "0.0%", "延伸期鎖在 FY2032 水準：non-GAAP 營業利益率持平（Assumed；SBC 占比下降的部分全數變成 GAAP 營業利益，改發現金的部分見 sbc_cash）", x="=$K[ebitnm]")
    R("ebitgm", "GAAP EBIT 利益率（GAAP EBIT ÷ 營收）", "%", ["=[ebitg]/[rev]"] * 3, "=[ebitg]/[rev]", "0.0%", "G13 驗收 (c)：FY2037 為正", x="same")
    R("othx", "利息收入與其他（淨額）", "US$M", ["=h_oth_24", "=h_oth_25", "=h_oth_26"], "=ysd*[cash-1]", "#,##0.0", "預測＝淨收益率 × 期初現金與投資；公允價值變動不預測")
    R("ptix", "稅前利益", "US$M", ["=h_pti_24", "=h_pti_25", "=h_pti_26"], "=[ebitg]+[othx]", "#,##0.0")
    R("taxx", "所得稅", "US$M", ["=h_tax_24", "=h_tax_25", "=h_tax_26"], "=MAX(tax_floor*[rev],tax*[ptix])", "#,##0.0", "GAAP 稅前接近零或為負時仍有稅費（下限 ＝ FY2026 稅費占營收）")
    R("nix", "稅後淨利（GAAP）", "US$M", ["=h_ni_24", "=h_ni_25", "=h_ni_26"], "=[ptix]-[taxx]", "#,##0.0", bold=True)
    R("pxb", "買回價（現價以 ke 推算）", "US$", None, "=px*(1+ke)^[tt]", "#,##0.00")
    R("shend", "稀釋股數（期末水準）", "百萬股", [None, None, "=sh_q4"], "=[shend-1]*(1+dil)-bb/[pxb]", "#,##0.0")
    R("shavg", "稀釋加權股數（歷史＝GAAP 加權平均；預測以 Non-GAAP 稀釋股數起點滾動）", "百萬股", ["=h_shdil_24", "=h_shdil_25", "=h_shdil_26"], "=([shend-1]+[shend])/2", "#,##0.0")
    R("epsx", "GAAP 稀釋 EPS", "US$", ["=h_eps_24", "=h_eps_25", "=h_eps_26"], "=[nix]/[shavg]", "0.00")
    R("ngni", "Non-GAAP 淨利（(Non-GAAP 營業利益＋其他收入) × (1 − 稅率)）", "US$M", ["=h_ngni_24", "=h_ngni_25", "=h_ngni_26"], "=([ngebit]+[othx])*(1-tax)", "#,##0.0")
    R("ngeps", "Non-GAAP 稀釋 EPS", "US$", ["=h_ngeps_24", "=h_ngeps_25", "=h_ngeps_26"], "=[ngni]/[shavg]", "0.00", bold=True)
    HD("四、現金流（公司 FCF 定義：營業現金流 − 資本支出 − 資本化軟體；SBC 不扣）")
    R("dax", "折舊與攤銷", "US$M", ["=h_dep_24+h_amort_24", "=h_dep_25+h_amort_25", "=h_dep_26+h_amort_26"], "=dep_pct*[rev]+[amortx]", "#,##0.0", "延伸期＝折舊占營收 × 營收（不含收購無形資產攤銷）", x="=dep_pct*[rev]")
    R("cxx", "資本支出（含資本化內部使用軟體）", "US$M", ["=h_cx_24+h_csw_24", "=h_cx_25+h_csw_25", "=h_cx_26+h_csw_26"], "=cx_pct*[rev]", "#,##0.0", "延伸期（G13b 定稿）：占營收由 FY2032 比率 c32 線性走到 FY2037 目標 c37（可升可降；第 k 年＝c32＋ext_cx×(c37−c32)×k÷5）；c37＝折舊占營收＋FY2037 營運資金淨流入占營收＋(g÷RONIC)×MAX(0,FY2037 NOPAT)÷FY2037 營收（見下方 c37 列），使 FY2037 FCFF＝NOPAT×(1−g÷RONIC)", x="=($K[cxx]/$K[rev]+ext_cx*({c37}-$K[cxx]/$K[rev])*{k}/5)*[rev]")
    R("nwc", "營運資金淨流入（含遞延收入）", "US$M", None, "=nwc_r*([rev]-[rev-1])", "#,##0.0", x="same")
    R("cfo", ("營業活動現金流（淨利＋非現金 SBC＋折舊攤銷＋營運資金淨流入）" if SBC_RECON else "營業活動現金流（淨利＋SBC〔現金流量表口徑，全數非現金〕＋折舊攤銷＋營運資金淨流入）"), "US$M", ["=h_ocf_24", "=h_ocf_25", "=h_ocf_26"], ("=[nix]+[sbcx]*sbc_nc+[dax]+[nwc]" if SBC_RECON else "=[nix]+[sbcx]+[dax]+[nwc]"), "#,##0.0")
    R("fcf", "自由現金流（扣股利前；本公司無股利）", "US$M", ["=[cfo]-[cxx]"] * 3, "=[cfo]-[cxx]", "#,##0.0", bold=True)
    R("fcfm", "自由現金流率", "%", ["=[fcf]/[rev]"] * 3, "=[fcf]/[rev]", "0.0%")
    R("cash", "現金與投資（年底；扣買回）", "US$M", [None, "=h_cashinv_25", "=h_cashinv_26"], "=[cash-1]+[fcf]-bb", "#,##0.0")
    HD("五、FCFF DCF（標準規格：NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；期中折現）")
    R("nopat", "NOPAT（GAAP EBIT × (1 − DCF 現金稅率)；股票薪酬不加回；EBIT 為負時不計稅負益）", "US$M", None, "=IF([ebitg]>0,[ebitg]*(1-tax_dcf),[ebitg])", "#,##0.0", x="same")
    R("fcff", "FCFF（無槓桿自由現金流）", "US$M", None, "=[nopat]+[dax]-[cxx]+[nwc]", "#,##0.0", bold=True, x="same")
    R("dfm", "期中折現因子", "x", None, "=1/(1+wacc)^([tt]-0.5)", "0.0000", "各年現金流期中折現；延伸期第 k 年折現年數＝FY2032 的 5.5 年 ＋ k；永續價值折現年數見下方「永續價值現值」列（年底，G14）", x="same")
    R("pv", "FCFF 現值", "US$M", None, "=[fcff]*[dfm]", "#,##0.0", x="same")
    R("fcffs", "FCFF（股票薪酬加回；只作對照）", "US$M", None, "=[fcff]+[sbcx]", "#,##0.0", "延伸期加回額＝收斂後占比 × 營收（G13 第 7 條）", x="same")
    R("pvs", "FCFF 現值（股票薪酬加回；只作對照）", "US$M", None, "=[fcffs]*[dfm]", "#,##0.0", x="same")
    rows = {}; r = 4
    for s in spec:
        if s.get("hdr"): r += 1; s["row"] = r; r += 1; continue
        s["row"] = r; rows[s["key"]] = r; r += 1
    scal_start = r + 1
    sc_rows = {}
    scal = [
        ("ebitn", "終端年 EBIT（FY2032 Non-GAAP 營業利益 − 股票薪酬 − 雇主薪資稅；排除收購無形資產攤銷與整合費用）", "US$M", "=K{ngebit}-K{sbcx}" + ("" if SBC_RECON else "-K{ptxx}")),
        ("nopat33", "終端年 NOPAT（ext_on＝0 口徑：FY2033＝終端年 EBIT × (1＋g) × (1 − 稅率)；EBIT 為負不計稅）", "US$M", "=IF(C{ebitn}>0,C{ebitn}*(1+g)*(1-tax_dcf),C{ebitn}*(1+g))"),
        ("ronic", "RONIC（預設＝WACC）", "%", "=wacc+ronic_x"),
        ("tv0", "永續價值（ext_on＝0 口徑：FY2032 年底）", "US$M", "=IF(tv_alt=1,K{fcff}*(1+g)/(wacc-g),C{nopat33}*(1-g/C{ronic})/(wacc-g))"),
        ("pvtv0", "永續價值現值（ext_on＝0 口徑：FY2032 年底，折 6 年；tv_end＝0 為前一版慣例折 5.5 年）", "US$M", "=C{tv0}/(1+wacc)^(6-0.5*(1-tv_end))"),
        ("ebit37", "延伸期終點 EBIT（FY2037；G13b）", "US$M", "=P{ebitg}"),
        ("c37", "延伸期終點資本支出占營收目標 c37（＝折舊占營收＋FY2037 營運資金淨流入占營收＋(g÷RONIC)×MAX(0,FY2037 NOPAT)÷FY2037 營收；ext_cx＝1 時第 k 年由 FY2032 比率線性走到本值）", "%", "=dep_pct+P{nwc}/P{rev}+(g/C{ronic})*MAX(0,P{nopat})/P{rev}"),
        ("cx37", "FY2037 實際資本支出占營收（讀 FY2037 欄）", "%", "=P{cxx}/P{rev}"),
        ("fn37", "FY2037 FCFF ÷ NOPAT（NOPAT 為正時應等於 1 − g÷RONIC，與永續價值公式的再投資率一致）", "x", '=IF(P{nopat}>0,P{fcff}/P{nopat},"N/M")'),
        ("nopat38", "終端年 NOPAT（ext_on＝1 口徑：FY2038＝FY2037 EBIT × (1＋g) × (1 − 稅率)；EBIT 為負不計稅）", "US$M", "=IF(C{ebit37}>0,C{ebit37}*(1+g)*(1-tax_dcf),C{ebit37}*(1+g))"),
        ("tv37", "永續價值（ext_on＝1 口徑：FY2037 年底）", "US$M", "=IF(tv_alt=1,P{fcff}*(1+g)/(wacc-g),C{nopat38}*(1-g/C{ronic})/(wacc-g))"),
        ("pvtv37", "永續價值現值（ext_on＝1 口徑：FY2037 年底，折 11 年；tv_end＝0 為前一版慣例折 10.5 年）", "US$M", "=C{tv37}/(1+wacc)^(11-0.5*(1-tv_end))"),
        ("tv", "永續價值（採用：ext_on＝1 為 FY2037 年底，0 為 FY2032 年底）", "US$M", "=IF(ext_on=1,C{tv37},C{tv0})"),
        ("pvtv", "永續價值現值（採用；ext_on 切換）", "US$M", "=IF(ext_on=1,C{pvtv37},C{pvtv0})"),
        ("pvx", "明確期 FCFF 現值合計（FY2027–FY2032）", "US$M", "=SUM(F{pv}:K{pv})"),
        ("pvext", "延伸期 FCFF 現值合計（FY2033–FY2037；ext_on＝0 時為 0）", "US$M", "=IF(ext_on=1,SUM(L{pv}:P{pv}),0)"),
        ("ev", "企業價值 EV（原始讀數）", "US$M", "=C{pvx}+C{pvext}+C{pvtv}"),
        ("ncash", "淨現金（現金與短期投資 − 可轉債本金）", "US$M", "=cash_0-conv"),
        ("eqv", "股權價值", "US$M", "=C{ev}+C{ncash}"),
        ("shv", "評價日股數（流通股＋RSU＋PSA×計入比例＋選擇權庫藏股法）", "百萬股", "=sh_out+rsu+psu*psu_in+opt*MAX(0,1-opt_k/px)"),
        ("vps", "每股價值（評價日 2026-07-31）", "US$", "=C{eqv}/C{shv}"),
        ("roll", "推到目標時點的倍數（ke，自評價日起）", "x", "=(1+ke)^((tp_date-val_date)/365)"),
        ("evf", "加權用企業價值 EV（下限 0：MAX(0, EV)；G9 第 1 條，預設、可撤回；原始讀數見上方 EV 列）", "US$M", "=IF(ev_floor=1,MAX(0,C{ev}),C{ev})"),
        ("vpsf", "加權用每股價值（評價日；以加權用 EV 計）", "US$", "=(C{evf}+C{ncash})/C{shv}"),
        ("tpdcf", "DCF 目標價（目標時點；負值取 0）", "US$", "=MAX(0,C{vpsf}*C{roll})"),
        ("ebitns", "終端年 EBIT（股票薪酬加回；對照）", "US$M", "=C{ebitn}+K{sbcx}"),
        ("nopat33s", "終端年 NOPAT（股票薪酬加回；對照）", "US$M", "=C{ebitns}*(1+g)*(1-tax_dcf)"),
        ("tvs", "永續價值（股票薪酬加回；對照；ext_on＝0 口徑：FY2032 年底）", "US$M", "=IF(tv_alt=1,K{fcffs}*(1+g)/(wacc-g),C{nopat33s}*(1-g/C{ronic})/(wacc-g))"),
        ("ebit37s", "延伸期終點 EBIT（股票薪酬加回；對照；FY2037 EBIT ＋ 收斂後占比 × 營收）", "US$M", "=C{ebit37}+P{sbcx}"),
        ("nopat38s", "終端年 NOPAT（股票薪酬加回；對照；ext_on＝1 口徑：FY2038）", "US$M", "=C{ebit37s}*(1+g)*(1-tax_dcf)"),
        ("tvs37", "永續價值（股票薪酬加回；對照；ext_on＝1 口徑：FY2037 年底）", "US$M", "=IF(tv_alt=1,P{fcffs}*(1+g)/(wacc-g),C{nopat38s}*(1-g/C{ronic})/(wacc-g))"),
        ("evsb", "企業價值 EV（股票薪酬加回；對照；ext_on＝1 時含延伸期加回現值與 FY2037 年底永續價值）", "US$M", "=SUM(F{pvs}:K{pvs})+IF(ext_on=1,SUM(L{pvs}:P{pvs})+C{tvs37}/(1+wacc)^(11-0.5*(1-tv_end)),C{tvs}/(1+wacc)^(6-0.5*(1-tv_end)))"),
        ("vpss", "每股價值（股票薪酬加回；評價日；對照）", "US$", "=(C{evsb}+C{ncash})/C{shv}"),
        ("tpdcfs", "DCF（股票薪酬加回）目標價（目標時點；對照，不進加權目標價）", "US$", "=MAX(0,C{vpss}*C{roll})"),
        ("tvsh", "永續價值占 EV", "%", '=IF(C{ev}>0,C{pvtv}/C{ev},"N/M")'),
        ("ttmt", "目標時點 TTM 營收（FY2027 ＋ 目標日距 FY2027 年底的比例 × FY2028 增量）", "US$M", "=F{rev}+MIN(1,MAX(0,(tp_date-DATE(2027,7,31))/365))*(G{rev}-F{rev})"),
        # v0.4：同業與歷史 P/S 的市值都是「收盤 × 基本流通股數」，所以每股要除以基本股數（目標時點、含模型自己的淨發行與買回），不除以含未歸屬 RSU 的稀釋股數；DCF 仍用稀釋股數
        ("shb", "目標時點基本股數（流通股 × (1＋年淨發行)^持有年數 − 年買回 ÷ 現價 × 持有年數；不含未歸屬 RSU、PSA 與選擇權）", "百萬股", "=sh_out*(1+dil)^((tp_date-px_date)/365)-bb/px*(tp_date-px_date)/365"),
        ("tpcmp", "Comparable 目標價（同業中位 P/S × 歷史相對倍數 × 目標時點 TTM 營收 ÷ 目標時點基本股數）", "US$", "=ps_med*rel_use*C{ttmt}/C{shb}"),
        ("tps", "情境目標價（DCF 與 Comparable 依權重）", "US$", "=w_dcf*C{tpdcf}+(1-w_dcf)*C{tpcmp}"),
        ("gate", "收支關卡：FY2027–FY2031 自由現金流（扣股利）合計", "US$M", "=SUM(F{fcf}:J{fcf})"),
    ]
    r = scal_start; ws.cell(r - 1, 1, "六、DCF 彙總與目標價").font = BOLD
    for k, lab, u, f in scal:
        sc_rows[k] = r; r += 1
    allrows = dict(rows); allrows.update({k: v for k, v in sc_rows.items()})
    pat = re.compile(r"\[([a-z0-9_A-Z]+?)(-1)?\]")
    LK = rows
    def conv(t, col, prevcol):
        def sub(m):
            k, prev = m.group(1), m.group(2)
            return f"{prevcol if prev else col}{LK[k]}"
        t = re.sub(r"\$E\[([A-Za-z0-9_]+)\]", lambda m: f"$E${LK[m.group(1)]}", t)
        t = re.sub(r"\$K\[([A-Za-z0-9_]+)\]", lambda m: f"$K{LK[m.group(1)]}", t)
        return pat.sub(sub, t)
    ws["A3"] = "項目"; ws["B3"] = "單位"
    for y in YEARS: ws[f"{COLS[y]}3"] = f"FY{y}{'A' if y <= 2026 else 'E'}"
    for k_ in range(1, 6): ws[f"{CL(11 + k_)}3"] = f"FY{2032 + k_}E"
    ws["Q3"] = "說明"
    for c in "ABCDEFGHIJKLMNOPQ": ws[f"{c}3"].font = BOLD
    for s in spec:
        if s.get("hdr"):
            ws.cell(s["row"], 1, s["label"]).font = BOLD; continue
        r = s["row"]; ws.cell(r, 1, s["label"]); ws.cell(r, 2, s["unit"])
        if s["bold"]: ws.cell(r, 1).font = BOLD
        for i, y in enumerate(YEARS):
            col = COLS[y]; prevcol = CL(2 + i)
            if s["key"] == "yr": v = y
            elif y <= 2026:
                h = s["h"]; v = h[i] if h else None
                if isinstance(v, str): v = conv(v, col, prevcol)
            else:
                v = s["f"]; v = conv(v, col, prevcol) if v else None
            if v is None: continue
            c = ws[f"{col}{r}"]; c.value = v; c.number_format = s["fmt"]
        xf = s.get("x")
        if xf:
            for k_ in range(1, 6):
                col = CL(11 + k_); prevcol = CL(10 + k_)
                if s["key"] == "yr": v = 2032 + k_
                else:
                    t = s["f"] if xf == "same" else xf
                    v = conv(t.replace("{k}", str(k_)).replace("{c37}", f"$C${sc_rows['c37']}"), col, prevcol)
                c = ws[f"{col}{r}"]; c.value = v; c.number_format = s["fmt"]
        if s["note"]: ws.cell(r, 17, s["note"])
    for k, lab, u, f in scal:
        r = sc_rows[k]; ws.cell(r, 1, lab); ws.cell(r, 2, u)
        ff = f.format(**{kk: vv for kk, vv in allrows.items()})
        c = ws.cell(r, 3, ff); c.number_format = "#,##0.00" if u in ("US$", "x") else ("0.0%" if u == "%" else "#,##0.0")
    ws.column_dimensions["A"].width = 78; ws.column_dimensions["B"].width = 9; ws.column_dimensions["Q"].width = 70
    for y in YEARS: ws.column_dimensions[COLS[y]].width = 11
    for c_ in "LMNOP": ws.column_dimensions[c_].width = 11
    # 標準損益表（GAAP；HTML 與規格 D 節用）
    r = max(sc_rows.values()) + 2
    ws.cell(r, 1, "標準損益表（GAAP；US$M，EPS 為 US$）——由上方各列引用").font = BOLD; r += 1
    std = {}
    LK = dict(rows)
    ws.cell(r, 1, "標準損益表年度"); std["hdr"] = r
    for y in YEARS: ws[f"{COLS[y]}{r}"] = f"FY{y}{'A' if y <= 2026 else 'E'}"
    r += 1
    def srow(key, label, f_hist, f_fut=None, fmt="#,##0.0", unit="US$M"):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit); std[key] = r
        for i, y in enumerate(YEARS):
            col = COLS[y]; prevcol = CL(2 + i)
            t = f_hist if (y <= 2026 or f_fut is None) else f_fut
            if t is None: continue
            ws[f"{col}{r}"] = conv(t, col, prevcol) if "[" in t else t
            ws[f"{col}{r}"].number_format = fmt
        LK[key] = r
        r += 1
    srow("rev", "營收", "=[rev]")
    srow("yoy", "營收年增率", "=[rev]/[rev-1]-1", fmt="0.0%", unit="%")
    ws[f"C{std['yoy']}"] = "=C%d/h_rev_23-1" % std["rev"]
    ws[f"C{std['yoy']}"].number_format = "0.0%"
    srow("cogs", "營業成本", None)
    srow("gp", "毛利", None)
    srow("gm", "毛利率", "=[gp]/[rev]", fmt="0.0%", unit="%")
    srow("opex", "營業費用", None)
    srow("oi", "營業利益", "=[ebitg]")
    srow("om", "營業利益率", "=[oi]/[rev]", fmt="0.0%", unit="%")
    srow("oth", "其他收入（淨額）", "=[othx]")
    srow("pti", "稅前利益", "=[ptix]")
    srow("tax", "所得稅", "=[taxx]")
    srow("ni", "稅後淨利", "=[nix]")
    srow("nm", "淨利率", "=[ni]/[rev]", fmt="0.0%", unit="%")
    srow("eps", "EPS（完全稀釋，GAAP）", "=[epsx]", fmt="0.00", unit="US$")
    ws.cell(r, 1, "比率區").font = BOLD; std["ratio"] = r; r += 1
    ws.cell(r, 1, "營收年增率（比率區）"); ws.cell(r, 2, "%"); std["r_yoy"] = r
    ws.cell(r + 1, 1, "毛利率（比率區）"); ws.cell(r + 1, 2, "%"); std["r_gm"] = r + 1
    ws.cell(r + 2, 1, "營業利益率（比率區）"); ws.cell(r + 2, 2, "%"); std["r_om"] = r + 2
    ws.cell(r + 3, 1, "淨利率（比率區）"); ws.cell(r + 3, 2, "%"); std["r_nm"] = r + 3
    ws.cell(r + 4, 1, "淨利年增率"); ws.cell(r + 4, 2, "%"); std["r_niy"] = r + 4
    for i, y in enumerate(YEARS):
        col = COLS[y]; prevcol = CL(2 + i)
        ws[f"{col}{r}"] = f"={col}{std['yoy']}"; ws[f"{col}{r+1}"] = f"={col}{std['gm']}"; ws[f"{col}{r+2}"] = f"={col}{std['om']}"; ws[f"{col}{r+3}"] = f"={col}{std['nm']}"
        if i > 0: ws[f"{col}{r+4}"] = f'=IF({prevcol}{std["ni"]}>0,{col}{std["ni"]}/{prevcol}{std["ni"]}-1,"N/M")'
        for k in range(5): ws[f"{col}{r+k}"].number_format = "0.0%"
    r += 6
    ws.cell(r, 1, "標準損益表說明：GAAP 口徑（財報法定口徑，便於對 10-K）；公司與市場主要使用 non-GAAP（上方「三、損益鏈」與 Non-GAAP EPS 列）。預測期營業成本＝FY2026 營業成本占總成本比 ×（營收 − GAAP EBIT），營業費用為其餘（Assumed 切分，不影響營業利益）。").alignment = Alignment(wrap_text=False)
    std["note"] = r
    for i, y in enumerate(YEARS):
        col = COLS[y]
        if y <= 2026:
            ws[f"{col}{std['cogs']}"] = f"=h_cogs_{str(y)[2:]}"; ws[f"{col}{std['opex']}"] = f"=h_opex_{str(y)[2:]}"
        else:
            ws[f"{col}{std['cogs']}"] = f"=cogs_sh*({col}{rows['rev']}-{col}{rows['ebitg']})"; ws[f"{col}{std['opex']}"] = f"=({col}{rows['rev']}-{col}{rows['ebitg']})-{col}{std['cogs']}"
        ws[f"{col}{std['gp']}"] = f"={col}{std['rev']}-{col}{std['cogs']}"
        for k in ("cogs", "opex", "gp"): ws[f"{col}{std[k]}"].number_format = "#,##0.0"
    ws.cell(r + 1, 1, "檢查：標準損益表 營業利益 − (毛利 − 營業費用)")
    for i, y in enumerate(YEARS):
        col = COLS[y]; ws[f"{col}{r+1}"] = f"={col}{std['oi']}-({col}{std['gp']}-{col}{std['opex']})"; ws[f"{col}{r+1}"].number_format = "0.0"
    std["chk"] = r + 1
    for y in YEARS:
        if y >= 2027:
            col = COLS[y]
            ws[f"{col}{rows['infsh']}"] = f"={col}{rows['dinf']}/{col}{std['cogs']}"
            ws[f"{col}{rows['infsh2']}"] = f"={col}{rows['dinf']}*TK!$C$12/TK!$C$11/{col}{std['cogs']}"
    ws.cell(std["chk"] + 1, 1, "檢查：營收 ＝ 各項乘積（FY2026 受保護單位 × 每單位營收 ÷ 1000 − 公司揭露 ARR）")
    ws[f"E{std['chk']+1}"] = f"=E{rows['chk4']}"
    allrows.update({"std_" + k: v for k, v in std.items()})
    rows.update({k: v for k, v in sc_rows.items()}); rows.update({"std_" + k: v for k, v in std.items()})
    return rows


# ====================================================================== 估值頁
def tier_f(u):
    return f'IF({u}>0.5,"強力買進",IF({u}>0.25,"買進",IF({u}>=-0.25,"中立",IF({u}>=-0.5,"放空","強力放空"))))'

def valuation(wb, S, RW):
    ws = S["Val"]; R = RW["PL"]
    ws["A1"] = "Val — 估值：DCF（FCFF）與同業 P/S（Comparable）加權；三情境各算一次再依權重加權"
    rows = {}
    def put(key, label, b=None, c=None, d=None, fmt="#,##0.00", note="", bold=False):
        r = put.r; rows[key] = r; put.r += 1
        ws.cell(r, 1, label).font = BOLD if bold else Font()
        for col, v in zip((2, 3, 4), (b, c, d)):
            if v is not None:
                cc = ws.cell(r, col, v); cc.number_format = fmt
        if note: ws.cell(r, 5, note)
        return r
    put.r = 3
    ws.cell(2, 1, "項目").font = BOLD; ws.cell(2, 2, "值／情境 A").font = BOLD; ws.cell(2, 3, "情境 B").font = BOLD; ws.cell(2, 4, "情境 C").font = BOLD
    put("sec1", "折現率（WACC，CAPM）", bold=True)
    put("rf", "無風險利率", "=rf", fmt="0.00%")
    put("beta", "β（Blume 調整後中位數）", "=beta", fmt="0.000")
    put("erp", "股權風險溢酬", "=erp", fmt="0.00%")
    put("ke", "股權成本 ke＝rf＋β×ERP", "=B{rf}+B{beta}*B{erp}", fmt="0.00%")
    put("kdat", "稅後債務成本", "=kd*(1-tax)", fmt="0.00%")
    put("ew", "股權市值（現價 × 評價日股數）", "=px*(sh_out+rsu)", fmt="#,##0")
    put("dw", "債務（可轉債本金）", "=conv", fmt="#,##0")
    put("wacc", "WACC（含 Sens 加減）", "=B{ew}/(B{ew}+B{dw})*B{ke}+B{dw}/(B{ew}+B{dw})*B{kdat}+wacc_adj", fmt="0.00%", bold=True)
    put("gg", "永續成長率 g", "=g", fmt="0.00%")
    put("ronic", "RONIC（預設＝WACC）", "=B{wacc}+ronic_x", fmt="0.00%")
    put("sec2", "目標價與評等（目標時點＝現價日起 12 個月）", bold=True)
    put("px", "現價（" + PXD + " 收盤）", "=px", fmt="#,##0.00")
    put("tp", "加權目標價（DCF 與 Comparable 加權）", "=w_dcf*B{tpdcf}+(1-w_dcf)*B{tpcmp}", bold=True)
    put("tpdcf", "DCF 目標價（三情境加權）", "=tp_wA*PL_A!C%d+tp_wB*PL!C%d+tp_wC*PL_C!C%d" % ((R["tpdcf"],) * 3))
    put("tpcmp", "Comparable 目標價（同業 P/S 法，三情境加權）", "=tp_wA*PL_A!C%d+tp_wB*PL!C%d+tp_wC*PL_C!C%d" % ((R["tpcmp"],) * 3))
    put("cons", "市場共識目標價（賣方 43 家平均，2026-11-26）", "=cons_tp", note="顯示用，只作對照，不進模型；多數在併購宣布後調整")
    put("up", "加權目標價上檔空間", "=B{tp}/B{px}-1", fmt="+0.0%;-0.0%")
    put("upd", "DCF 目標價上檔空間", "=B{tpdcf}/B{px}-1", fmt="+0.0%;-0.0%")
    put("upc", "Comparable 目標價上檔空間", "=B{tpcmp}/B{px}-1", fmt="+0.0%;-0.0%")
    put("tier", "級距（> +50%、> +25%、≥ −25%、≥ −50%）", '=' + tier_f("B{up}"))
    put("vrate", "估值評等（只看上檔空間）", '=' + tier_f("B{up}"), bold=True)
    put("gate", "入不敷出判定用（收支關卡：FY2027–FY2031 自由現金流扣股利合計，情境 B）", "=PL!C%d" % R["gate"], fmt="#,##0")
    put("gatev", "收支關卡 A／B／C（FY2027–FY2031 自由現金流扣股利合計，US$M）", "=PL_A!C%d" % R["gate"], "=PL!C%d" % R["gate"], "=PL_C!C%d" % R["gate"], fmt="#,##0")
    put("gtxt", "入不敷出判定", '=IF(B{gate}<0,"不通過","通過")')
    put("rec", "投資建議", '=IF(AND(B{gate}<0,OR(B{vrate}="強力買進",B{vrate}="買進")),"收支不足",B{vrate})', bold=True)
    put("scn", "情境目標價 A／B／C", "=PL_A!C%d" % R["tps"], "=PL!C%d" % R["tps"], "=PL_C!C%d" % R["tps"])
    put("scndcf", "情境 DCF 目標價 A／B／C", "=PL_A!C%d" % R["tpdcf"], "=PL!C%d" % R["tpdcf"], "=PL_C!C%d" % R["tpdcf"])
    put("scncmp", "情境 Comparable 目標價 A／B／C", "=PL_A!C%d" % R["tpcmp"], "=PL!C%d" % R["tpcmp"], "=PL_C!C%d" % R["tpcmp"])
    put("tpsb", "DCF（股票薪酬加回）目標價（三情境加權；只作對照，不進加權目標價）", "=tp_wA*PL_A!C%d+tp_wB*PL!C%d+tp_wC*PL_C!C%d" % ((R["tpdcfs"],) * 3), note="股票薪酬當非現金費用加回，股數未計未來發行，數字偏高")
    put("scnsb", "情境 DCF（股票薪酬加回）目標價 A／B／C", "=PL_A!C%d" % R["tpdcfs"], "=PL!C%d" % R["tpdcfs"], "=PL_C!C%d" % R["tpdcfs"])
    put("vpsb", "情境 DCF（股票薪酬加回）每股價值 A／B／C（評價日）", "=PL_A!C%d" % R["vpss"], "=PL!C%d" % R["vpss"], "=PL_C!C%d" % R["vpss"])
    put("scnw", "情境權重 A／B／C", "=tp_wA", "=tp_wB", "=tp_wC", fmt="0%")
    put("sec3", "DCF 彙總（情境 A／B／C；US$M）", bold=True)
    for k, lab, u in [("pvx", "明確期 FCFF 現值", "#,##0"), ("pvext", "延伸期 FCFF 現值（FY2033–FY2037；ext_on＝0 時為 0）", "#,##0"), ("pvtv", "永續價值現值（ext_on＝1 為 FY2037 年底、折 11 年；0 為 FY2032 年底、折 6 年；tv_end＝0 時各少半年）", "#,##0"), ("ev", "企業價值 EV", "#,##0"), ("ncash", "淨現金", "#,##0"), ("eqv", "股權價值", "#,##0"),
                      ("shv", "評價日股數（百萬）", "#,##0.0"), ("vps", "每股價值（評價日；原始讀數）", "#,##0.00"), ("tpdcf", "DCF 目標價", "#,##0.00"), ("tvsh", "永續價值占 EV", "0.0%"),
                      ("evf", "加權用企業價值 EV（下限 0＝MAX(0, EV)；G9 第 1 條，預設、可撤回：In 頁企業價值下限列改 0；原始讀數見上方 EV 列）", "#,##0"), ("vpsf", "加權用每股價值（評價日；以加權用 EV 計；進 DCF 目標價）", "#,##0.00")]:
        put("d_" + k, lab, "=PL_A!C%d" % R[k], "=PL!C%d" % R[k], "=PL_C!C%d" % R[k], fmt=u)
    put("sec4", "同業 P/S（Comparable 主腿；與歷史相對倍數同口徑）", bold=True)
    for tk, nm, kps, kpe, pev, pdt, psrc in PEERS:
        put("ps_" + tk, f"同業 P/S：{nm}（價格日 {PS_DATE[tk]}）", "=" + kps, fmt="0.00")
    put("psmed", "同業中位 P/S（7 家；不做迴歸）", "=MEDIAN(B{ps_PANW}:B{ps_S})", fmt="0.00", bold=True)
    put("adj", "歷史相對倍數（geo_base；PS 與 PSG 兩讀數幾何平均）", "=MIN(MAX(rel_adj,rel_pmin),rel_pmax)", fmt="0.00", note="夾在本公司近 20 季相對 P/S 最低到最高之間（規格第 5 節第 3 條；基準未觸界）。共用庫 relmult_hist（RelHist 頁；Derived）；主腿用 P/S 是為與 PS／PSG 相對值同口徑，避免重複計入利潤率差")
    put("ttm", "目標時點 TTM 營收（A／B／C；US$M）", "=PL_A!C%d" % R["ttmt"], "=PL!C%d" % R["ttmt"], "=PL_C!C%d" % R["ttmt"], fmt="#,##0")
    put("cmp", "Comparable 目標價（A／B／C）", "=PL_A!C%d" % R["tpcmp"], "=PL!C%d" % R["tpcmp"], "=PL_C!C%d" % R["tpcmp"])
    put("medwho", "同業中位數落在哪一家", '=IFERROR(' + "&".join('IF(ABS(B{ps_%s}-B{psmed})<0.000001,"%s","")' % (k[0], k[1]) for k in PEERS) + ',"")', note="7 家時中位數就是排序第 4 的那一家，同業比較等於拿這一家的 P/S 當尺")
    wt = "(tp_wA*B{ttm}+tp_wB*C{ttm}+tp_wC*D{ttm})/PL!C%d" % R["shb"]
    for a in ALT:
        q = ALTROW[a["key"]]
        put("alt_" + a["key"], "對照同業組合：" + a["label"] + "：加權目標價", f"=w_dcf*B{{tpdcf}}+(1-w_dcf)*RelHist!$B${q}*RelHist!$C${q}*" + wt, note=f'="同業中位 P/S "&TEXT(RelHist!$B${q},"0.00")&" × 係數 "&TEXT(RelHist!$C${q},"0.00")&"；上檔 "&TEXT(B{{alt_{a["key"]}}}/B{{px}}-1,"+0.0%;-0.0%")&"，"&' + tier_f("(B{alt_" + a["key"] + "}/B{px}-1)"))
    put("alt_now", "對照：相對倍數改用現行值（ZS 現價 P/S ÷ 同業中位）：加權目標價", "=w_dcf*B{tpdcf}+(1-w_dcf)*px*sh_out/ttm_rev*" + wt, note='="現行相對值 "&TEXT(px*sh_out/ttm_rev/B{psmed},"0.00")&"（現價已含收購溢價）；上檔 "&TEXT(B{alt_now}/B{px}-1,"+0.0%;-0.0%")&"，"&' + tier_f("(B{alt_now}/B{px}-1)"))
    put("brk", "跌破 −25%（中立變放空）的相對倍數臨界值（其餘不動）", "=(0.75*B{px}-w_dcf*B{tpdcf})/(1-w_dcf)/(B{psmed}*" + wt + ")")
    put("sec4b", "對照：前瞻本益比 Comparable（不進加權目標價；盈餘型倍數與 PS 相對值口徑不同）", bold=True)
    for tk, nm, kps, kpe, pev, pdt, psrc in PEERS:
        put("pe_" + tk, f"同業前瞻本益比：{nm}（價格日 {pdt}）", "=" + kpe, fmt="0.00")
    put("pemed", "同業前瞻本益比中位數（7 家；不做迴歸）", "=MEDIAN(B{pe_PANW}:B{pe_S})", fmt="0.00", bold=True)
    put("eps28", "FY2028 Non-GAAP EPS（A／B／C）", "=PL_A!G%d" % R["ngeps"], "=PL!G%d" % R["ngeps"], "=PL_C!G%d" % R["ngeps"])
    put("pxpe", "ZS 資料商前瞻本益比 ÷ 同業中位數（展示；本公司現行相對值）", "=pe_own/B{pemed}", fmt="0.00", note="分子為現價 ÷ FY2027 共識 non-GAAP EPS（Derived，會計年度口徑）；同業各列價格日不同（見列標籤），只作對照")
    put("pe1", "對照：前瞻本益比目標價，相對值 1.00（A／B／C）", "=B{pemed}*B{eps28}", "=B{pemed}*C{eps28}", "=B{pemed}*D{eps28}", note="不進加權目標價")
    put("pe2", "對照：前瞻本益比目標價，本公司現行相對值（A／B／C）", "=B{pemed}*B{pxpe}*B{eps28}", "=B{pemed}*B{pxpe}*C{eps28}", "=B{pemed}*B{pxpe}*D{eps28}", note="不進加權目標價")
    put("pemod", "ZS 現價 ÷ 模型 FY2027 Non-GAAP EPS（情境 B；NTM 近似）", "=px/PL!F%d" % R["ngeps"], fmt="0.00")
    put("sec5", "期間與評等邊界", bold=True)
    put("per_d", "折現期間（評價日 → 目標時點，年）", "=(tp_date-val_date)/365", fmt="0.00")
    put("per_h", "持有期間（現價日 → 目標時點，年）", "=(tp_date-px_date)/365", fmt="0.00")
    put("bdist", "加權上檔空間距最近評等邊界（百分點）", "=MIN(ABS(B{up}-0.5),ABS(B{up}-0.25),ABS(B{up}+0.25),ABS(B{up}+0.5))*100", fmt="0.0")
    put("bflag", "距邊界揭露（不到 5 個百分點才顯示）", '=IF(B{bdist}<5,"加權上檔空間距最近評等邊界只差 "&TEXT(B{bdist},"0.0")&" 個百分點","距最近評等邊界 "&TEXT(B{bdist},"0.0")&" 個百分點（未貼近）")')
    put("attr_d", "上檔空間歸因：DCF 貢獻（w × (DCF − 現價) ÷ 現價）", "=w_dcf*(B{tpdcf}-B{px})/B{px}", fmt="+0.0%;-0.0%")
    put("attr_c1", "上檔空間歸因：Comparable 同業中位倍數貢獻（(1 − w) × (Comparable ÷ 調整係數 − 現價) ÷ 現價）", "=(1-w_dcf)*(B{tpcmp}/rel_use-B{px})/B{px}", fmt="+0.0%;-0.0%")
    put("attr_c2", "上檔空間歸因：歷史相對倍數調整貢獻（(1 − w) × (Comparable − Comparable ÷ 調整係數) ÷ 現價）", "=(1-w_dcf)*(B{tpcmp}-B{tpcmp}/rel_use)/B{px}", fmt="+0.0%;-0.0%", note="三段相加＝加權上檔空間")
    # v0.4：併購加權對照。目標價與評等仍是獨立經營口徑；這裡把「交割換到 1.135 股 CRWD」與「破局回到獨立價值」按機率加權，CRWD 用市價與本庫模型目標價各算一次。
    IP = wb.defined_names["dl_p"].attr_text; ILO, IHI = IP.replace("$E$", "$D$"), IP.replace("$E$", "$F$")
    put("sec6", "併購加權對照（不進加權目標價；B 欄＝基準機率，C 欄＝低，D 欄＝高）", bold=True)
    put("dp", "交割機率（Assumed）", "=dl_p", "=" + ILO, "=" + IHI, fmt="0%")
    put("dmv", "交割價值：1.135 × CRWD 市價", "=dl_ratio*dl_crwd")
    put("dtv", "交割價值：1.135 × 本庫 CrowdStrike 模型目標價", "=dl_ratio*dl_crwd_tp")
    put("dmt", "併購加權價值（CRWD 用市價；破局用本模型獨立經營目標價）", *["=%s{dp}*$B{dmv}+(1-%s{dp})*$B{tp}" % (c, c) for c in "BCD"])
    put("dmr", "上列對應的評等（CRWD 用市價）", *["=" + tier_f("(%s{dmt}/$B{px}-1)" % c) for c in "BCD"])
    put("dtt", "併購加權價值（CRWD 用本庫模型目標價；破局用本模型獨立經營目標價）", *["=%s{dp}*$B{dtv}+(1-%s{dp})*$B{tp}" % (c, c) for c in "BCD"])
    put("dtr", "上列對應的評等（CRWD 用本庫模型目標價）", *["=" + tier_f("(%s{dtt}/$B{px}-1)" % c) for c in "BCD"])
    put("dbe", "CRWD 用本庫模型目標價時，交割機率超過多少就變放空", "=IF(B{tp}>0.75*B{px},(B{tp}-0.75*B{px})/(B{tp}-B{dtv}),0)", fmt="0%")
    put("dcr", "本庫對 CrowdStrike 的估值評等（目標價 ÷ 市價 − 1 的級距）", "=" + tier_f("(dl_crwd_tp/dl_crwd-1)"))
    put("dcp", "換股需發行的 CRWD 股數 ÷ 20% 上限（流通股＋未歸屬 RSU、PSA、選擇權）", "=dl_ratio*(sh_out+rsu+psu+opt)/(0.2*dl_csh)", fmt="0.0%", note="Derived，粗算；另計可轉債 if-converted 約 3.9 百萬股時更接近上限。超過時降低換股比例、差額以現金補足，總值大致不變")
    put("dm2", "破局改回到未受干擾價 194.34：併購加權價值（CRWD 用市價）", *["=%s{dp}*$B{dmv}+(1-%s{dp})*dl_unaff" % (c, c) for c in "BCD"])
    put("dm2r", "上列對應的評等（破局回未受干擾價，CRWD 用市價）", *["=" + tier_f("(%s{dm2}/$B{px}-1)" % c) for c in "BCD"])
    put("dt2", "破局改回到未受干擾價 194.34：併購加權價值（CRWD 用本庫模型目標價）", *["=%s{dp}*$B{dtv}+(1-%s{dp})*dl_unaff" % (c, c) for c in "BCD"])
    put("dt2r", "上列對應的評等（破局回未受干擾價，CRWD 用本庫模型目標價）", *["=" + tier_f("(%s{dt2}/$B{px}-1)" % c) for c in "BCD"])
    for r in range(3, put.r):
        for col in (2, 3, 4, 5):
            c = ws.cell(r, col)
            if isinstance(c.value, str) and "{" in c.value:
                c.value = re.sub(r"\{(\w+)\}", lambda m: str(rows[m.group(1)]), c.value)
    for k in ("ke", "wacc"): bname(wb, k, f"Val!$B${rows[k]}")
    bname(wb, "pe_med", f"Val!$B${rows['pemed']}"); bname(wb, "ps_med", f"Val!$B${rows['psmed']}")
    bname(wb, "rel_use", f"Val!$B${rows['adj']}")
    bname(wb, "pe_rel_live", f"Val!$B${rows['pxpe']}")
    ws.column_dimensions["A"].width = 78; ws.column_dimensions["E"].width = 70
    for c in "BCD": ws.column_dimensions[c].width = 14
    return rows


# ====================================================================== RelHist
ALTROW = {a["key"]: 63 + i for i, a in enumerate(ALT)}   # RelHist 頁對照同業組合表的列號（上方逐季與讀數區少於 60 列）
def relhist(wb, ws):
    g = RELG
    ws["A1"] = "RelHist — 歷史相對倍數（共用庫讀值）：本公司 ÷ 同業中位數的 PS 與 PSG 相對值；基準＝兩讀數幾何平均（Derived）"
    ws["A2"] = "來源：software_ai/data/relmult_hist/out/zscaler.json（" + RELJ["generated"] + "）；同業 " + "、".join(g["peers"]) + "；資料為共用庫自 StockAnalysis 季度比率頁取得。本頁數值為庫內讀值的逐點複製，改版時重讀 JSON。"
    ws["A3"] = RELJ["method"] + "。" + RELJ["align"] + "。" + RELJ["ttm_growth_method"]
    ws["A4"] = "套用（G6）：Comparable 主腿為同業 P/S × 本頁相對倍數 × 目標時點 TTM 營收 ÷ 目標時點基本股數，與 PS／PSG 相對值同口徑（相對值已內含利潤率差，不再套到盈餘型倍數）；前瞻本益比 Comparable 只作對照列。"
    for j, h in enumerate(["財季末（對齊日曆季末）", "實際財季末", "ZS 市銷率", "同業中位市銷率", "同業家數", "PS 相對值", "PSG 相對值"]):
        ws.cell(6, 1 + j, h).font = BOLD
    r0 = 7
    for i, (a, b) in enumerate(zip(g["ps_series"], g["psg_series"])):
        r = r0 + i
        ws.cell(r, 1, a["q"]); ws.cell(r, 2, a["actual"])
        for col, v in ((3, a["company"]), (4, a["peer_median"]), (5, a["n_peers"]), (6, a["rel"]), (7, b["rel"])):
            if v is not None:
                c = ws.cell(r, col, v); c.font = BLUE; c.number_format = "0.00"
    r = r0 + len(g["ps_series"]) + 1
    items = [("PS 讀數（歷史中位）", g["ps_reading"], "rel_ps"), ("PSG 讀數（歷史中位 × 現行 TTM 成長比）", g["psg_reading"], "rel_psg"),
             ("相對倍數基準 geo_base（兩讀數幾何平均）", g["geo_base"], "rel_med"), ("Sens 低（sens.low）", g["sens"]["low"], "rel_lo"), ("Sens 高（sens.high）", g["sens"]["high"], "rel_hi"),
             ("PS 單獨（ps_only）", g["sens"]["ps_only"], None), ("PSG 單獨（psg_only）", g["sens"]["psg_only"], None),
             ("PS 歷史最低／最高（係數的上下界）", g["ps_stats"]["min"], "rel_pmin"), ("", g["ps_stats"]["max"], "rel_pmax"), ("PSG 歷史最低／最高", g["sens"]["psg_low"], None), ("", g["sens"]["psg_high"], None),
             ("兩讀數差異（|PSG ÷ PS − 1|）", g["divergence"], None), ("差異是否超過 30%（1＝是）", 1 if g["divergence_gt_30pct"] else 0, "rel_div"),
             ("成長比（本公司 ÷ 同業中位；兩邊剔除併購）", g["growth_ratio"]["value"], "rel_gr"), ("本公司年增（不含 Red Canary；ARR 代理）", g["growth_ratio"]["company_g"], None), ("同業中位年增（PANW 剔除 CyberArk、Chronosphere）", g["growth_ratio"]["peer_median_g"], None),
             ("對照：未剔除併購的本公司 TTM 營收年增", g["growth_ratio"]["company_g_raw"], None), ("對照：未剔除併購的相對倍數", g["geo_raw"], None),
             ("有效點數 PS", g["valid_points"]["ps"], None), ("有效點數 PSG", g["valid_points"]["psg"], None)]
    for lab, v, nm in items:
        ws.cell(r, 1, lab); c = ws.cell(r, 2, v); c.font = BLUE; c.number_format = "0.00"
        if nm: bname(wb, nm, f"RelHist!$B${r}")
        r += 1
    ws.cell(r, 1, "base_source"); ws.cell(r, 2, g["base_source"]); r += 1
    ws.cell(r, 1, "本公司現行前瞻本益比相對值（資料商，Val 頁；對照，不進基準）"); c = ws.cell(r, 2, "=pe_rel_live"); c.number_format = "0.00"
    assert r < 60, r
    ws.cell(61, 1, "對照同業組合：各組合的同業中位 P/S（價格日 " + PXD + "）與以同一批歷史資料重算的相對倍數（Derived；data/tools/relmult_hist.py；只作對照）").font = BOLD
    for j, h in enumerate(["組合", "同業中位 P/S", "相對倍數（已夾在歷史範圍內）", "未夾住的相對倍數", "歷史最低", "歷史最高", "同業"]): ws.cell(62, 1 + j, h).font = BOLD
    for a in ALT:
        rr = ALTROW[a["key"]]; ws.cell(rr, 1, a["label"]); ws.cell(rr, 7, "、".join(a["peers"]))
        for j, k in enumerate(("ps_med", "rel", "geo", "lo", "hi")): c = ws.cell(rr, 2 + j, a[k]); c.font = BLUE; c.number_format = "0.00"
    ws.column_dimensions["A"].width = 70
    for c in "BCDEFG": ws.column_dimensions[c].width = 18


# ====================================================================== RevDCF
def revdcf(wb, ws, R, V, sens=None):
    ws["A1"] = "RevDCF — 反向 DCF：現價隱含什麼（情境 B；DCF 單法；封閉解，EV 對核心 Non-GAAP 營業利益率分段線性，GAAP EBIT 為負的年度不計稅；v0.2 起含延伸期 FY2033–FY2037，終值在 FY2037 年底，ext_on＝0 時回到 v0.1 的 FY2032 年底口徑）"
    ws["A2"] = "只解一個變數：核心 Non-GAAP 營業利益率起點（其後每年改善路徑不動，含終值）；其餘輸入不動。反解值是「DCF 目標價＝現價」的點，不是評等門檻（第 4 條）；加權目標價另含同業 P/S，不在此解。現價已含 CrowdStrike 全股票併購的影響（見 Recon 6b），隱含值不是 ZS 獨立經營價值。"
    rows = {}
    def put(key, label, f, fmt="#,##0.00", note=""):
        r = put.r; rows[key] = r; put.r += 1
        ws.cell(r, 1, label); c = ws.cell(r, 2, f); c.number_format = fmt
        if note: ws.cell(r, 3, note)
    put.r = 4
    P = lambda k: f"PL!C{R[k]}"
    F = lambda k: f"PL!F{R[k]}:K{R[k]}"
    FX = lambda k: f"PL!L{R[k]}:P{R[k]}"
    put("px", "現價", "=px")
    put("vv", "現價折回評價日的每股價值（以 ke 折現）", "=px/(1+ke)^((px_date-val_date)/365)")
    put("shv", "評價日股數（百萬）", "=" + P("shv"), "#,##0.0")
    put("evt", "現價隱含企業價值 EV（US$M）", "=B{vv}*B{shv}-" + P("ncash"), "#,##0")
    put("evb", "模型 EV（情境 B）", "=" + P("ev"), "#,##0")
    put("d1", "每 1 個百分點核心率對 EV 的影響（明確期；EBIT 為正的年度扣稅）", "=0.01*SUMPRODUCT(((%s>0)*(1-tax_dcf)+(%s<=0)*1),(%s+%s),%s)" % (F("ebitg"), F("ebitg"), F("rev"), F("eros"), F("dfm")), "#,##0")
    put("d2", "每 1 個百分點核心率對 EV 的影響（終值；ext_on＝1 時為 FY2037 年底終值，折 11 年）", "=IF(tv_alt=1,0,IF(ext_on=1,0.01*(PL!K%d+PL!K%d)/PL!K%d*PL!P%d*(1+g)*IF(%s>0,1-tax_dcf,1)*(1-g/%s)/(wacc-g)/(1+wacc)^(11-0.5*(1-tv_end)),0.01*(PL!K%d+PL!K%d)*(1+g)*IF(%s>0,1-tax_dcf,1)*(1-g/%s)/(wacc-g)/(1+wacc)^(6-0.5*(1-tv_end))))" % (R["rev"], R["eros"], R["rev"], R["rev"], P("ebit37"), P("ronic"), R["rev"], R["eros"], P("ebitn"), P("ronic")), "#,##0")
    put("m0", "模型核心 Non-GAAP 營業利益率", "=nm_0", "0.0%")
    put("m1", "現價隱含核心 Non-GAAP 營業利益率起點（改善路徑不動）", "=B{m0}+(B{evt}-B{evb})/(B{d1}+B{d1x}+B{d2})*0.01", "0.0%")
    put("pvx", "明確期 FCFF 現值（情境 B；US$M）", "=" + P("pvx"), "#,##0")
    put("tvn", "現價所需終值（ext_on＝1 為 FY2037 年底，0 為 FY2032 年底；US$M）", "=IF(ext_on=1,(B{evt}-B{pvx}-B{pvext})*(1+wacc)^(11-0.5*(1-tv_end)),(B{evt}-B{pvx})*(1+wacc)^(6-0.5*(1-tv_end)))", "#,##0")
    put("tvm", "模型終值（同上年底，US$M）", "=" + P("tv"), "#,##0")
    put("qq", "所需終值 × (WACC − g) ÷ 終端年 NOPAT（＜1 才有 RONIC 解）", "=B{tvn}*(wacc-g)/IF(ext_on=1," + P("nopat38") + "," + P("nopat33") + ")", "0.00")
    put("rq", "現價所需 RONIC（其餘不動；模型取 WACC）", '=IF(B{qq}<1,g/(1-B{qq}),"無解")', "0.0%")
    put("m1x", "隱含 Non-GAAP 營業利益率 − 模型", "=B{m1}-B{m0}", "+0.0%;-0.0%")
    put("evs", "現價隱含 EV ÷ FY2027E 營收（情境 B）", "=B{evt}/PL!F%d" % R["rev"], "0.0")
    put("evs2", "模型 EV ÷ FY2027E 營收", "=B{evb}/PL!F%d" % R["rev"], "0.0")
    put("tvsh", "模型永續價值占 EV", "=" + P("tvsh"), "0.0%")
    put("sbc", "對照：FY2032 SBC 占營收（模型）", "=PL!K%d/PL!K%d" % (R["sbcx"], R["rev"]), "0.0%")
    put("d1x", "每 1 個百分點核心率對 EV 的影響（延伸期 FY2033–FY2037；ext_on＝0 時為 0；FY2032 利益率變動帶入延伸期；已扣 ext_cx＝1 時資本支出目標 c37 隨 FY2037 NOPAT 連動的部分）", "=IF(ext_on=1,0.01*(PL!K%d+PL!K%d)/PL!K%d*(SUMPRODUCT(((%s>0)*(1-tax_dcf)+(%s<=0)*1),%s,%s)-ext_cx*(g/%s)*(PL!P%d>0)*(1-tax_dcf)*SUMPRODUCT(%s,(PL!L%d:P%d-PL!K%d)/5,%s)),0)" % (R["rev"], R["eros"], R["rev"], FX("ebitg"), FX("ebitg"), FX("rev"), FX("dfm"), P("ronic"), R["ebitg"], FX("rev"), R["tt"], R["tt"], R["tt"], FX("dfm")), "#,##0")
    put("pvext", "延伸期 FCFF 現值（情境 B；US$M；ext_on＝0 時為 0）", "=" + P("pvext"), "#,##0")
    put("sbc37", "對照：FY2037 SBC 占營收（模型；延伸期終點）", "=PL!P%d" % R["sbcp"], "0.0%")
    rv = (sens or {}).get("rev") or {}
    put("fm", "整本重算反解（靜態值；只在 ext_on＝1 時有效）：使情境 B 模型 EV＝現價隱含 EV 的核心 Non-GAAP 營業利益率起點（靜態值，建置時以 LibreOffice 全活頁簿重算割線反解；不隨 In 頁連動）", rv.get("m"), "0.0%")
    put("fev", "整本重算反解（靜態值；只在 ext_on＝1 時有效）：上列利益率下的情境 B 模型 EV（US$M；應等於現價隱含 EV）", rv.get("ev"), "#,##0")
    put("fgap", "封閉解 − 整本重算反解（百分點；封閉解把各年稅負區間固定在基準，跨過 EBIT 為零的年度會有偏差，以整本重算為準）", ("=(B{m1}-B{fm})*100" if rv else None), "+0.0;-0.0")
    put("mh", "標題用：現價隱含核心 Non-GAAP 營業利益率起點（ext_on＝1 時取整本重算反解，否則取封閉解）", "=IF(AND(ext_on=1,ISNUMBER(B{fm})),B{fm},B{m1})", "0.0%")
    put("shx", "模型 FY2033 起（延伸期＋永續價值）現值占 EV（情境 B；與「永續價值占 EV」並列看，後者在 ext_on＝1 時只含終值）", '=IF(' + P("ev") + '>0,(' + P("pvext") + '+' + P("pvtv") + ')/' + P("ev") + ',"N/M")', "0.0%")
    th = (sens or {}).get("thr") or {}
    _bl = thr_side(sens) == "below"
    _hi, _lo = ("不高於", "不低於") if _bl else ("高於", "低於")      # below：回到 −25% 之上的條件；above：跌破 −25% 的條件
    _goal = "加權上檔空間才不低於 −25%" if _bl else "加權上檔空間就會跌破 −25%"
    put("thh", "成立條件（靜態值；建置時整本重算割線反解；其餘輸入為基準時有效，改動 In 頁後不連動）：使加權目標價剛好等於現價 × 0.75（−25% 級距邊界）；基準評等在邊界的哪一側見 Val 頁，以下各項各自只動一個輸入、其餘不動", None, "@")
    put("th1", f"成立條件一：FY2037 與終值期 SBC 占營收（sbc_term）{_hi}此值（精確值往不利方向取到 0.1%：回到 −25% 之上時無條件捨去，跌破時無條件進位），{_goal}；對照區間 8%–15%；空白＝單獨動此項不會跨過邊界", ((math.floor if _bl else math.ceil)(th["sbc_term"]["x"] * 1000) / 1000 if th.get("sbc_term") else None), "0.0%")
    put("th1t", "上列條件的整本重算驗證：精確值下的加權目標價（US$；應等於現價 × 0.75）", (th.get("sbc_term") or {}).get("tp"), "0.00")
    put("th2", f"成立條件二：SBC 占比下降部分改發現金薪酬的比例（sbc_cash）{_hi}此值；為負值或空白＝單獨動此項不會跨過邊界（比例不能小於 0）", (round(th["sbc_cash"]["x"], 3) if th.get("sbc_cash") else None), "0.0%")
    put("th2t", "上列條件的整本重算驗證：精確值下的加權目標價（US$；應等於現價 × 0.75）", (th.get("sbc_cash") or {}).get("tp"), "0.00")
    put("th3", f"成立條件三：歷史相對倍數（rel_adj）{_lo}此值（精確值往不利方向取到 0.001：回到 −25% 之上時無條件進位，跌破時無條件捨去）；基準見 In 頁，區間見 In 頁 D、F 欄；空白＝單獨動此項不會跨過邊界", ((math.ceil if _bl else math.floor)(th["rel_adj"]["x"] * 1000) / 1000 if th.get("rel_adj") else None), "0.000")
    put("th3t", "上列條件的整本重算驗證：精確值下的加權目標價（US$；應等於現價 × 0.75）", (th.get("rel_adj") or {}).get("tp"), "0.00")
    put("th4", f"成立條件四：現價（px）{_hi}此值（精確值往不利方向取到 0.01：回到 −25% 之上時無條件捨去，跌破時無條件進位；其餘輸入含目標價不動，現價經目標時點與 WACC 權重影響目標價，故以整本重算解）", ((math.floor if _bl else math.ceil)(th["px"]["x"] * 100) / 100 if th.get("px") else None), "0.00")
    put("th4t", "上列條件的整本重算驗證：精確值下的加權目標價（US$；應等於現價 × 0.75）", (th.get("px") or {}).get("tp"), "0.00")
    put("thb", "上列目標價下緣（基準現價 × 0.75；US$；成立條件一至三的目標）", (th.get("target")), "0.00")
    put("note", "解讀", '=IF(B{mh}>1,"無解：核心 Non-GAAP 營業利益率須達 "&TEXT(B{mh},"0%")&"，超過 100%（營收全部變成利益也不夠）。RONIC＝WACC 時永續成長不增加價值（終值＝NOPAT×(1＋g)÷WACC），"&IF(ISNUMBER(B{rq}),"須 RONIC 達 "&TEXT(B{rq},"0.0%")&"（模型 "&TEXT(wacc,"0.0%")&"）或明確期營收與利益遠高於模型。","任何 RONIC 都不夠，須明確期營收與利益遠高於模型。"),"現價隱含核心 Non-GAAP 營業利益率 "&TEXT(B{mh},"0.0%")&IF(AND(ext_on=1,ISNUMBER(B{fm})),"（整本重算反解；封閉解 "&TEXT(B{m1},"0.0%")&" 為分段線性近似）","（封閉解）")&"，"&IF(B{mh}>B{m0},"高於","低於")&"模型的 "&TEXT(B{m0},"0.0%")&"（差 "&TEXT(ABS(B{mh}-B{m0})*100,"0.0")&" 個百分點）。")')
    for r in range(4, put.r):
        c = ws.cell(r, 2)
        if isinstance(c.value, str) and "{" in c.value: c.value = re.sub(r"\{(\w+)\}", lambda m: str(rows[m.group(1)]), c.value)
    ws.column_dimensions["A"].width = 70; ws.column_dimensions["B"].width = 16
    return rows


# ====================================================================== Recon
def recon(wb, ws, R, V):
    ws["A1"] = "Recon — 對帳：模型（情境 B）與公司指引、市場共識、實績的口徑對照；方向字樣由公式依數值組字（第 31、57 條）"
    r = 3; RC = {}
    def head(t, cols):
        nonlocal r
        ws.cell(r, 1, t).font = BOLD; r += 1
        for j, h in enumerate(cols):
            if h: ws.cell(r, 1 + j, h).font = BOLD
        r += 1
    def row(key, vals, fmts=None):
        nonlocal r
        RC[key] = r
        for j, v in enumerate(vals):
            if v is None: continue
            c = ws.cell(r, 1 + j, v)
            if fmts and j < len(fmts) and fmts[j]: c.number_format = fmts[j]
        r += 1
    def rng(m, lo, hi, dec="0.0"):
        return (f'=IF({m}>{hi},"高於指引上緣 "&TEXT(({m}/{hi}-1)*100,"{dec}")&" 個百分點",IF({m}<{lo},"低於指引下緣 "&TEXT((1-{m}/{lo})*100,"{dec}")&" 個百分點","落在指引區間內"))')
    P = lambda k, col="F": f"PL!{col}{R[k]}"
    head("1. 合併層：FY2027 模型（情境 B）對公司舊指引與共識（公司已於 2026-11-23 撤回指引，下列指引只作歷史對照；X3）", ["項目", "模型（情境 B）", "指引低", "指引高", "共識", "判定（模型對指引）", "說明"])
    row("rev", ["FY2027 營收（US$M）", "=" + P("rev"), "=g_rev_lo", "=g_rev_hi", "=cons_rev27", rng("B{r}", "C{r}", "D{r}", "0.00"), "舊指引 2026-09-03 發布、2026-11-23 撤回；共識 44 家 2026-11-26；模型不向指引收斂；指引不含 CrowdStrike 併購"], [None, N0, N0, N0, N0])
    row("arr", ["FY2027 年底 ARR（US$B；模型）對指引（US$M 換算）", "=" + P("ARR"), "=g_arr_lo/1000", "=g_arr_hi/1000", None, rng("B{r}", "C{r}", "D{r}"), "ARR 為公司自訂指標；單位成長為 Assumed，不以指引校準"], [None, "0.000", "0.000", "0.000"])
    row("ngop", ["FY2027 Non-GAAP 營業利益（US$M）", "=" + P("ngebit"), "=g_ngop_lo", "=g_ngop_hi", None, rng("B{r}", "C{r}", "D{r}"), "指引約 23.7% 營業利益率；模型基準為 FY2026 實績起點加每年改善，扣 AI 增量成本"], [None, N0, N0, N0])
    row("nm", ["FY2027 Non-GAAP 營業利益率（指引為中點營業利益 ÷ 中點營收）", "=" + P("ngm"), "=(g_ngop_lo+g_ngop_hi)/(g_rev_lo+g_rev_hi)", "=(g_ngop_lo+g_ngop_hi)/(g_rev_lo+g_rev_hi)", None, '=IF(B{r}>D{r},"高於指引 "&TEXT((B{r}-D{r})*100,"0.0")&" 個百分點",IF(B{r}<C{r},"低於指引 "&TEXT((C{r}-B{r})*100,"0.0")&" 個百分點","與指引相同"))', "Derived"], [None, "0.0%", "0.0%", "0.0%"])
    row("eps", ["FY2027 Non-GAAP EPS（US$）", "=" + P("ngeps"), "=g_eps_lo", "=g_eps_hi", "=cons_eps27", rng("B{r}", "C{r}", "D{r}"), "共識 44 家；模型股數另依淨發行推算（指引股數約 173 百萬含可轉債 if-converted）"], [None, "0.00", "0.00", "0.00", "0.00"])
    row("sh", ["FY2027 稀釋加權股數（百萬）", "=" + P("shavg"), "=g_sh", "=g_sh", None, '=IF(ABS(B{r}/D{r}-1)<=0.01,"與指引約相同",IF(B{r}>D{r},"高於指引 ","低於指引 ")&TEXT(ABS(B{r}/D{r}-1)*100,"0.0")&"%")', "指引約 173；模型 GAAP 式滾動起點為 Non-GAAP 稀釋股數 166.5（含 if-converted 3.9）"], [None, "#,##0.0", "#,##0", "#,##0"])
    row("fcf", ["FY2027 自由現金流率（模型；與公司定義同：OCF − 資本支出 − 資本化軟體）", "=" + P("fcfm"), "=g_fcf_lo", "=g_fcf_hi", None, '=IF(B{r}>D{r},"高於指引上緣 "&TEXT((B{r}-D{r})*100,"0.0")&" 個百分點",IF(B{r}<C{r},"低於指引下緣 "&TEXT((C{r}-B{r})*100,"0.0")&" 個百分點","落在指引區間內"))', "口徑相同；模型現金稅與營運資金為 Assumed"], [None, "0.0%", "0.0%", "0.0%"])
    r += 1
    head("1b. FY2026 指引沿革與實績（指引為 Interested-party；實績為 Verified）", ["項目", "初始指引中點", "Q1 後中點", "Q2 後中點", "Q3 後中點", "實績", "實績 ÷ 初始中點 − 1"])
    row("h_rev", ["FY2026 營收（US$M）", "=(g0_rev_lo+g0_rev_hi)/2", "=(g1_rev_lo+g1_rev_hi)/2", "=(g2_rev_lo+g2_rev_hi)/2", "=(g3_rev_lo+g3_rev_hi)/2", "=h_rev_26", "=F{r}/B{r}-1"], [None, N0, N0, N0, N0, N0, "+0.0%;-0.0%"])
    row("h_op", ["FY2026 Non-GAAP 營業利益（US$M）", "=(g0_op_lo+g0_op_hi)/2", None, None, "=(g3_op_lo+g3_op_hi)/2", "=h_ngebit_26", "=F{r}/B{r}-1"], [None, N0, None, None, N0, N0, "+0.0%;-0.0%"])
    row("h_arr", ["FY2026 年底 ARR（US$M）", "=(g0_arr_lo+g0_arr_hi)/2", None, None, "=(g3_arr_lo+g3_arr_hi)/2", "=h_arr_26*1000", "=F{r}/B{r}-1"], [None, N0, None, None, N0, N0, "+0.0%;-0.0%"])
    row("h_q4", ["FY2026 Q4 營收（US$M；Q3 後指引中點對實績）", "=(g4q_rev_lo+g4q_rev_hi)/2", None, None, None, "=Q!F4", "=F{r}/B{r}-1"], [None, "#,##0.0", None, None, None, N0, "+0.0%;-0.0%"])
    row("h_q4o", ["FY2026 Q4 Non-GAAP 營業利益（US$M）", "=(g4q_op_lo+g4q_op_hi)/2", None, None, None, "=Q!F7", "=F{r}/B{r}-1"], [None, "#,##0.0", None, None, None, "#,##0.0", "+0.0%;-0.0%"])
    if Q1ON:
        row("q1_rev", ["FY2027 Q1 營收（US$M；Q4 財報時對 Q1 的指引中點對實績）", "=(g_q1_rev_lo+g_q1_rev_hi)/2", None, None, None, "=Q!C%d" % Q1R["rev"], "=F{r}/B{r}-1"], [None, "#,##0.0", None, None, None, "#,##0.0", "+0.0%;-0.0%"])
        row("q1_op", ["FY2027 Q1 Non-GAAP 營業利益（US$M；同上）", "=(g_q1_op_lo+g_q1_op_hi)/2", None, None, None, "=Q!C%d" % Q1R["ngebit"], "=F{r}/B{r}-1"], [None, "#,##0.0", None, None, None, "#,##0.0", "+0.0%;-0.0%"])
        row("q1_new", ["FY2027 指引現況與 Q1 Non-GAAP 稀釋 EPS（US$）", "已撤回", None, None, None, 1.23, "公司 2026-11-23 的 FY2027 Q1 新聞稿寫明因與 CrowdStrike 的交易撤回先前指引、取消原定法說會；沒有新指引。來源：ZS 8-K（Item 2.02）附件 99.1，accession 0001193125-26-470942（網址見 Sources 頁）"], [None, None, None, None, None, "0.00"])
    ws.cell(RC["h_rev"], 8, '="管理層指引每一季都上調，實績高於初始中點 "&TEXT(G{r},"0.0%")&"；模型不套用此歷史慣性（指引保守度只是觀察，不是證據）"'.replace("{r}", str(RC["h_rev"])))
    r += 1
    if not Q1ON:
        head("1c. 模型 FY2027 與近期實績的關係（量測；不改值，不向指引收斂）", ["項目", "FY2026 Q4", "FY2026 全年", "模型 FY2027（情境 B）", "指引／共識", "判讀（公式組字）", "說明"])
        row("c_arr", ["年底 ARR（US$B）", "=h_arr_26", "=h_arr_25", "=" + P("ARR"), '="指引 "&TEXT(g_arr_lo/1000,"0.00")&"–"&TEXT(g_arr_hi/1000,"0.00")', '="FY2026 淨新增 "&TEXT(B{r}-C{r},"0.00")&"；模型 FY2027 淨新增 "&TEXT(D{r}-B{r},"0.00")&"；指引中點隱含淨新增 "&TEXT((g_arr_lo+g_arr_hi)/2000-B{r},"0.00")', "ARR 指引不含 CrowdStrike 併購"], [None, "0.00", "0.00", "0.00"])
        row("c_nm", ["Non-GAAP 營業利益率", "=Q!F7/Q!F4", "=h_ngebit_26/h_rev_26", "=" + P("ngm"), '="指引 "&TEXT((g_ngop_lo+g_ngop_hi)/(g_rev_lo+g_rev_hi),"0.0%")', '="Q4 "&TEXT(B{r},"0.0%")&"、全年 "&TEXT(C{r},"0.0%")&"，模型 FY2027 "&TEXT(D{r},"0.0%")&"；nm_0 以全年為起點，不以單季調整"', "Q4 為季節性高點"], [None, "0.0%", "0.0%", "0.0%"])
        row("c_sbc", ["SBC-related charges ÷ 營收", "=Q!F8/Q!F4", "=h_sbc_26/h_rev_26", "=PL!F%d/PL!F%d" % (R["sbcx"], R["rev"]), "Sens 區間 20%–28%", '="Q4 "&TEXT(B{r},"0.0%")&"（FY2026 各季 "&TEXT(MIN(Q!C8/Q!C4,Q!D8/Q!D4,Q!E8/Q!E4,Q!F8/Q!F4),"0.0%")&"–"&TEXT(MAX(Q!C8/Q!C4,Q!D8/Q!D4,Q!E8/Q!E4,Q!F8/Q!F4),"0.0%")&"）；全年 "&TEXT(C{r},"0.0%")&"，模型 FY2027 "&TEXT(D{r},"0.0%")', "FY2024–FY2026 占營收近乎持平（調節表口徑 25.3%→25.1%），故基準年降幅只取 0.4 點"], [None, "0.0%", "0.0%", "0.0%"])
        row("c_fcf", ["自由現金流率", "=Q!F9/Q!F4", "=h_fcf_26/h_rev_26", "=" + P("fcfm"), '="指引 "&TEXT(g_fcf_lo,"0.0%")&"–"&TEXT(g_fcf_hi,"0.0%")', '="FY2026 FCF 率 "&TEXT(C{r},"0.0%")&"（FY2025 "&TEXT(h_fcf_25/h_rev_25,"0.0%")&"）；Q4 欄為 OCF 率（單季未扣資本支出），僅參考"', "Q4 欄＝單季營業現金流 ÷ 營收"], [None, "0.0%", "0.0%", "0.0%"])
        r += 1
    else:
        q = Q1R
        head("1c. 模型 FY2027 與近期實績的關係（量測；不改值，不向指引收斂）", ["項目", "FY2027 Q1", "FY2026 全年", "模型 FY2027（情境 B）", "指引／共識", "判讀（公式組字）", "說明"])
        def Z(t, *v):
            for i, x in enumerate(v): t = t.replace("@%d" % (i + 1), str(x))
            return t
        row("c_rev", ["營收（US$M）", "=Q!C" + str(q["rev"]), "=h_rev_26", "=" + P("rev"), '="指引 "&TEXT(g_rev_lo,"#,##0")&"–"&TEXT(g_rev_hi,"#,##0")',
             Z('="Q1 年增 "&TEXT(Q!E@1,"0.0%")&"（FY2026 全年 "&TEXT(h_rev_26/h_rev_25-1,"0.0%")&"）；模型 FY2027 年增 "&TEXT(D{r}/C{r}-1,"0.0%")&"，需 Q2–Q4 平均單季 "&TEXT((D{r}-B{r})/3,"#,##0")&"（Q1 為 "&TEXT(B{r},"#,##0")&"，即單季平均環比成長約 "&TEXT(((D{r}-B{r})/3/B{r})^(1/2)-1,"0.0%")&"）"', q["rev"]),
             "Q1 為 10-Q 實績；舊指引已於 2026-11-23 撤回（見 1b）"], [None, "#,##0.0", "#,##0.0", "#,##0.0"])
        row("c_arr", ["年底 ARR（US$B）", "=Q!C" + str(q["arr"]), "=h_arr_26", "=" + P("ARR"), '="指引 "&TEXT(g_arr_lo/1000,"0.00")&"–"&TEXT(g_arr_hi/1000,"0.00")',
             Z('="Q1 淨新增 "&TEXT(B{r}-C{r},"0.00")&"（FY2026 Q1 "&TEXT(Q!D@1-Q!C11,"0.00")&"；FY2026 全年 "&TEXT(h_arr_26-h_arr_25,"0.00")&"）；模型 FY2027 全年淨新增 "&TEXT(D{r}-C{r},"0.00")&"，Q2–Q4 需再淨新增 "&TEXT(D{r}-B{r},"0.00")&"；指引中點隱含全年淨新增 "&TEXT((g_arr_lo+g_arr_hi)/2000-C{r},"0.00")', q["arr"]),
             "ARR 為公司自訂指標；Q1 數字取自 10-Q MD&A"], [None, "0.000", "0.000", "0.000"])
        row("c_nm", ["Non-GAAP 營業利益率", "=Q!C" + str(q["ngm"]), "=h_ngebit_26/h_rev_26", "=" + P("ngm"), '="指引 "&TEXT((g_ngop_lo+g_ngop_hi)/(g_rev_lo+g_rev_hi),"0.0%")',
             Z('="Q1 "&TEXT(B{r},"0.0%")&"（FY2026 Q1 "&TEXT(Q!D@1,"0.0%")&"，FY2026 全年 "&TEXT(C{r},"0.0%")&"），模型 FY2027 "&TEXT(D{r},"0.0%")&"；nm_0 以全年為起點，不以單季調整"', q["ngm"]),
             "Q1 為季節性低點（FY2026 Q1 比全年低 0.7 點）"], [None, "0.0%", "0.0%", "0.0%"])
        row("c_sbc", ["SBC（現金流量表口徑）÷ 營收", "=Q!C" + str(q["sbcr"]), "=h_sbcnc_26/h_rev_26", "=PL!F" + str(R["sbcx"]) + "/PL!F" + str(R["rev"]), "Sens 區間 19.5%–27.5%",
             Z('="Q1 "&TEXT(B{r},"0.0%")&"（FY2026 Q1 "&TEXT(Q!D@1,"0.0%")&"），FY2026 全年 "&TEXT(C{r},"0.0%")&"，模型 FY2027 "&TEXT(D{r},"0.0%")&"；Q1 高於模型 "&TEXT((B{r}-D{r})*100,"0.0")&" 個百分點，仍在 Sens 區間內，一季不改值；Q1 重組含 SBC 6.1"', q["sbcr"]),
             "事先寫定重判條件：連續兩季高於 27.5%（Sens 上緣）即重判基準與年降幅"], [None, "0.0%", "0.0%", "0.0%"])
        row("c_fcf", ["自由現金流率", "=Q!C" + str(q["fcfr"]), "=h_fcf_26/h_rev_26", "=" + P("fcfm"), '="指引 "&TEXT(g_fcf_lo,"0.0%")&"–"&TEXT(g_fcf_hi,"0.0%")',
             Z('="Q1 "&TEXT(B{r},"0.0%")&"（FY2026 Q1 "&TEXT(Q!D@1,"0.0%")&"；Q1 含應收款收款季節性與 ESPP 時點，Q1 資本支出 124.6 比上年同期 35.0 大增）；FY2026 全年 "&TEXT(C{r},"0.0%")&"，模型 FY2027 "&TEXT(D{r},"0.0%")', q["fcfr"]),
             "單季不外推"], [None, "0.0%", "0.0%", "0.0%"])
        row("c_dep", ["折舊（不含收購無形資產）÷ 營收", "=Q!C" + str(q["dep"]) + "/Q!C" + str(q["rev"]), "=h_dep_26/h_rev_26", "=dep_pct", None,
             Z('="Q1 "&TEXT(B{r},"0.0%")&"（上年同期 "&TEXT(Q!D@1/Q!D@2,"0.0%")&"），模型 dep_pct "&TEXT(D{r},"0.0%")&"（FY2026 全年）；FY2027 起設備耐用年限由 5 年延為 6 年（10-Q Note 1），Q1 折舊占營收低於全年 "&TEXT((C{r}-B{r})*100,"0.0")&" 個百分點"', q["dep"], q["rev"]),
             "量測，不改值：折舊率對 DCF 為次要項（Sens dep_pct）；折舊較低同時使 EBIT 較高，兩者在 FCFF 內部分抵銷"], [None, "0.0%", "0.0%", "0.0%"])
        row("c_rst", ["重組費用（調節項；US$M）", "=Q!C" + str(q["rst"]), "=h_rst_26", "=rst_27", None,
             '="Q1 認列 "&TEXT(B{r},"0.0")&"（不含重組相關 SBC 6.1；Note 9 合計 19.0），公司稱預計再認列至多約 20（含 SBC）；模型 FY2027 "&TEXT(D{r},"0.0")&"（In 頁 rst_27，取自 10-K 期後事項 30–33）"',
             "量測，不改值（Q1 已落在 10-K 預估範圍內）"], [None, "#,##0.0", "#,##0.0", "#,##0.0"])
    r += 1
    head("2. 逐分部（單一應報導分部、單一營收線；地理揭露見 Hist 頁，不建模）", ["項目", "FY2026 模型欄", "公司揭露", "差額", None, "指引／共識", "說明"])
    row("t", ["合併營收", "=PL!E%d" % R["rev"], "=h_rev_26", "=B{r}-C{r}", None, "指引見第 1 節", "歷史＝公司揭露"], [None, N0, N0, "0.0"])
    row("q", ["最近四季合計 − FY2026 全年（營收）", "=Q!I4", None, None, None, "Q 頁", "應為 0"], [None, "0.0"])
    row("geo", ["地理合計 − 營收（美國＋EMEA＋亞太＋其他）", "=PL!E%d" % R["chk2"], None, None, None, "應為 0", "10-K 地理附註；美國占 FY2026 營收 53%（Derived）"], [None, "0.0"])
    r += 1
    head("3. 一次性項目與有機成長（FY2026；Derived）", ["項目", "值", None, None, None, "說明", "出處"])
    row("org", ["不含 Red Canary 的 ARR 年增（Red Canary 營收貢獻未找到；ARR 貢獻 141 為公司揭露）", "=(h_arr_26*1000-arr_rc)/(h_arr_25*1000)-1", None, None, None, "", "FY2026 Q4 財報新聞稿"], [None, "0.0%"])
    row("orgg", ["合併 ARR 年增", "=h_arr_26/h_arr_25-1", None, None, None, '="合併年增 "&TEXT(B{r},"0.0%%")&"，不含 Red Canary 年增 "&TEXT(B%d,"0.0%%")&"，差 "&TEXT((B{r}-B%d)*100,"0.0")&" 個百分點來自併購"' % (RC["org"], RC["org"]), "Derived"], [None, "0.0%"])
    row("bridge", ["GAAP 營業利益調節（Non-GAAP 營業利益 − 股票薪酬 − 攤銷 − 併購費用 − 重組）－公司揭露", "=PL!E%d" % R["chk5"], None, None, None, "應為 0（四捨五入）", "Non-GAAP 調節表"], [None, "0.0"])
    row("sbcm", ["FY2026 GAAP 營業利益率 vs Non-GAAP 營業利益率（差額來源為調節表 SBC 與相關雇主薪資稅）", "=h_ebit_26/h_rev_26", "=h_ngebit_26/h_rev_26", None, None, '="差 "&TEXT((C{r}-B{r})*100,"0.0")&" 個百分點，主要為股票薪酬 "&TEXT(h_sbc_26/h_rev_26,"0.0%")&"（占營收）"', ""], [None, "0.0%", "0.0%"])
    r += 1
    head("4. 同業可比性（7 家；價格日不一，逾期者標示；每組不足 8 家不做迴歸，X8）", ["同業", "P/S（x）", "前瞻本益比（x）", "價格日", "與現價日相差交易日", "會計口徑", "說明"])
    for tk, nm, kps, kpe, pev, pdt, psrc in PEERS:
        nd = NSTALE[tk]
        row("peer_" + tk, [f"{nm}（{tk}）", "=" + kps, "=" + kpe, PS_DATE[tk] + ("" if pdt == PS_DATE[tk] else "（P/S）；前瞻本益比 " + pdt), nd, "US GAAP；成長與利益率未取得同口徑，故不調整", ("逾期（相差超過 2 個交易日）" if nd > 2 else "未逾期") + "（以 P/S 價格日計；前瞻本益比價格日 " + pdt + "，對照列）"], [None, "0.00", "0.00"])
    row("psmed", ["同業中位數", "=ps_med", "=pe_med", None, None, "", "P/S 為主腿；本益比為對照"], [None, "0.00", "0.00"])
    row("zs", ["ZS 自身（現價 " + f"{PXCL:.2f}" + "）", ("=px*sh_out/ttm_rev" if Q1ON else "=px*sh_out/h_rev_26"), "=pe_own", None, None, "", ("P/S：現價 × 流通股 ÷ 最近四季 TTM 營收（FY2026 Q2–Q4 加 FY2027 Q1；Q 頁，3,513.7）；共用庫 peer_ps 檔的 ZS 自身 P/S 仍用 FY2026 全年 3,352.5（未含 Q1），兩者差在分母" if Q1ON else "P/S：現價 × 流通股 ÷ TTM 營收（FY2026 全年 3,352.5；2026-10-31 季度尚未滾入）")], [None, "0.00", "0.00"])
    row("pemod", ["ZS 現價 ÷ 模型 FY2027 Non-GAAP EPS（情境 B）", "=Val!B%d" % V["pemod"], None, None, None, "分母：模型情境 B、FY2027（8 月至 7 月）", "倍數分母標示（第 43 條）"], [None, "0.00"])
    r += 1
    head("5. Tokenomics 讀值（只讀快照，不自行估價）", ["項目", "值", None, None, None, "說明", "出處"])
    row("tkv", ["快照版本", TK["source"]["version"], None, None, None, "commit " + TK["source"]["commit"][:10], "software_ai/unit_economics/data/tk_snapshot.json"])
    row("tk1", ["取用層級每成功任務推論成本（市場價，US$/次）", "=TK!C11", None, None, None, "", "TK 頁"], [None, "0.0000"])
    row("tk2", ["對照：全成本（模型商自做成本下限，US$/次）", "=TK!C12", None, None, None, "", "TK 頁；只作對照"], [None, "0.0000"])
    row("tk3", ["FY2032 推論成本增量 ÷ 營業成本（情境 B）", "=" + P("infsh", "K"), None, None, None, "", "PL 頁"], [None, "0.000%"])
    r += 1
    head("6. DCF 股票薪酬加回讀數（只作對照，不進加權目標價；G 節規格）", ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明", "出處"])
    row("sb1", ["DCF（股票薪酬費用化，標準）目標價", "=Val!B%d" % V["scndcf"], "=Val!C%d" % V["scndcf"], "=Val!D%d" % V["scndcf"], "=Val!B%d" % V["tpdcf"], "標準規格：股票薪酬費用化、RONIC＝WACC", "Val 頁"], [None, "0.00", "0.00", "0.00", "0.00"])
    row("sb2", ["DCF（股票薪酬加回）每股價值（評價日）", "=Val!B%d" % V["vpsb"], "=Val!C%d" % V["vpsb"], "=Val!D%d" % V["vpsb"], None, "FCFF 與終端 NOPAT 都加回 SBC-related charges", "PL 頁"], [None, "0.00", "0.00", "0.00"])
    row("sb3", ["DCF（股票薪酬加回）目標價", "=Val!B%d" % V["scnsb"], "=Val!C%d" % V["scnsb"], "=Val!D%d" % V["scnsb"], "=Val!B%d" % V["tpsb"], '="加回後 "&TEXT(E{r},"0")&" 美元，為標準 DCF 的 "&TEXT(E{r}/E{rm2},"0.0")&" 倍、現價的 "&TEXT(E{r}/px,"0%")&"；股數未計未來發行，只作對照"', "Val 頁"], [None, "0.00", "0.00", "0.00", "0.00"])
    row("sb4", ["加權目標價（DCF 改取加回讀數；算術對照＝w × 加回 DCF ＋ (1 − w) × Comparable，不進模型）", None, None, None, "=w_dcf*Val!B%d+(1-w_dcf)*Val!B%d" % (V["tpsb"], V["tpcmp"]), '="上檔空間 "&TEXT(E{r}/px-1,"+0.0%;-0.0%")&"，級距"&' + tier_f("(E{r}/px-1)"), "Derived；Val 頁加回 DCF 與 Comparable 的加權"], [None, None, None, None, "0.00"])
    r += 1
    head("6b. CrowdStrike 全股票併購（2026-11-23 公告；未交割，不入模型；本模型為獨立經營口徑）", ["項目", "值", None, None, None, "說明", "出處"])
    row("d1", ["公告隱含每股價值（2026-11-20 CRWD 收盤 × 交換比例）", "=dl_val", None, None, None, "每 1 ZS 換 1.135 CRWD", "ZS 8-K 附件 99.1"], [None, "0.00"])
    row("d2", ["(b1) 交割路徑價值 1：1.135 × CRWD " + PXD + " 收盤（" + f"{CRWD_CL:.2f}" + "）＝以該收盤計的隱含每股價值", "=dl_ratio*dl_crwd", None, None, None, '="現價 "&TEXT(px,"0.00")&" 對本讀數折讓 "&TEXT(1-px/B{r},"0.0%")&"（市場對交割、反壟斷與時間的折價）；CRWD 收盤 ' + f"{CRWD_CL:.2f}" + '（共用資料檔）；11-20 收盤 229.44 × 1.135 ＝ 260.41 與公告一致"', "Derived；共用資料檔 software_ai/data/px（Yahoo Finance 日線收盤）"], [None, "0.00"])
    row("d3", ["模型加權目標價 ÷ 隱含每股價值 − 1", "=Val!B%d/B%d-1" % (V["tp"], RC["d2"]), None, None, None, '="模型目標價 "&TEXT(Val!B%d,"0")&"，隱含併購價值 "&TEXT(B%d,"0")&"；兩者是不同命題（獨立經營價值 vs 交易對價）"' % (V["tp"], RC["d2"]), "Derived"], [None, "+0.0%;-0.0%"])
    row("d4", ["ZS 付 CRWD 終止費 ÷ 股權市值", "=dl_fee/(px*(sh_out+rsu))", None, None, None, "特定情形；協議沒有 CRWD 付 ZS 的終止費", "ZS 8-K 合併協議摘要"], [None, "0.0%"])
    row("d5", ["同業 P/S 中位數：排除 CRWD（6 家）", "=MEDIAN(Val!B%d:B%d,Val!B%d:B%d)" % (V["ps_PANW"], V["ps_PANW"], V["ps_FTNT"], V["ps_S"]), None, None, None, '="含 CRWD（7 家）"&TEXT(ps_med,"0.00")&"，排除後 "&TEXT(B{r},"0.00")&"；CRWD 同為被併購方的買方，其股價與 P/S 受交易影響"', "Sens 案 ps_ex_crwd"], [None, "0.00"])
    row("d7", ["(a) 獨立經營加權目標價 ÷ 未受干擾價格（ZS 2026-11-20 收盤 194.34）− 1", "=Val!B%d/dl_unaff-1" % V["tp"], None, None, None, '="未受干擾價格 "&TEXT(dl_unaff,"0.00")&"（Derived：260.41 ÷ 1.34）；對照現價上檔 "&TEXT(Val!B%d,"+0.0%%;-0.0%%")&"，評等 "&Val!B%d' % (V["up"], V["vrate"]), "Derived；本模型加權目標價為『獨立價值』"], [None, "+0.0%;-0.0%"])
    row("d8", ["(a) 上列讀數對應的評等（同 Val 頁級距）", "=" + tier_f("B%d" % RC["d7"]), None, None, None, "以未受干擾價格為分母重算上檔空間的評等；現價分母的評等見 Val 頁", "Derived"])
    row("d9", ["(b2) 交割路徑價值 2：1.135 × CRWD 個股模型現行成品加權目標價（" + f"{CRWD_TP:.2f}" + "；" + CRWD_FILE + " Val 頁；建置時讀取）", "=dl_ratio*dl_crwd_tp", None, None, None, '="CRWD 模型加權目標價 "&TEXT(dl_crwd_tp,"0.00")&"（該檔現價 ' + f"{CRWD_PX_AT:.2f}" + '，上檔 ' + f"{CRWD_UP:+.1%}" + '）；本讀數是把 CRWD 模型的獨立經營價值換成 ZS 股數，含 CRWD 模型的全部假設，只作量級"', "Derived；repo 內他公司模型輸出"], [None, "0.00"])
    row("d10", ["(c1) 損益兩平交割機率（讀數 b1）＝（現價 − 獨立價值）÷（交割路徑價值 − 獨立價值）；獨立價值＝本模型加權目標價", "=IF(B%d=Val!B%d,\"N/M\",(px-Val!B%d)/(B%d-Val!B%d))" % (RC["d2"], V["tp"], V["tp"], RC["d2"], V["tp"]), None, None, None, '=IF(ISNUMBER(B{r}),IF(AND(B{r}>=0,B{r}<=1),"現價相當於以 "&TEXT(B{r},"0%%")&" 的交割機率混合兩個價值（模型獨立價值 "&TEXT(Val!B%d,"0.00")&"、交割路徑價值 "&TEXT(B%d,"0.00")&"）","現價在兩個價值區間之外，無損益兩平機率解"),"N/M")' % (V["tp"], RC["d2"]), "Derived；口徑粗略：獨立價值為 12 個月目標價、交割路徑價值為今日 CRWD 換算且未折現，交割預計 CRWD FY2028 下半年，只作量級"], [None, "0.0%"])
    row("d11", ["(c2) 損益兩平交割機率（讀數 b2）", "=IF(B%d=Val!B%d,\"N/M\",(px-Val!B%d)/(B%d-Val!B%d))" % (RC["d9"], V["tp"], V["tp"], RC["d9"], V["tp"]), None, None, None, '=IF(ISNUMBER(B{r}),IF(AND(B{r}>=0,B{r}<=1),"現價相當於以 "&TEXT(B{r},"0%%")&" 的交割機率混合兩個價值","現價 "&TEXT(px,"0.00")&" 高於兩個價值（獨立價值 "&TEXT(Val!B%d,"0.00")&"、交割路徑價值 "&TEXT(B%d,"0.00")&"）：無損益兩平機率解；不論交割與否，在此讀數下現價都高於價值"),"N/M")' % (V["tp"], RC["d9"]), "Derived；同上口徑"], [None, "0.0%"])
    row("d12", ["(d) 交易期間放空 ZS 的經濟意義", "放空 ZS ≈ 放空 CRWD ＋ 價差風險", None, None, None, "交易期間放空 ZS 大致等於放空 1.135 股 CRWD 再加上價差（現價對交割路徑價值）的風險：現價與 CRWD 股價連動，交割若失敗才回到獨立價值", "Derived"])
    row("d6", ["處理", "獨立經營口徑；現價已含交易預期（機率加權的交易價值與獨立價值混合）。評等為獨立經營口徑，現價受換股條款錨定，不宜單獨據以操作", None, None, None, "模型目標價不是對交易結果的預測", "不入模型的理由：交割機率與條件調整無可觀察量化"])
    r += 1
    head("7. 風險登錄（未建模的尾端風險；第 10、19 條）", ["風險", "是否建模", "理由", None, None, "觀察指標", None])
    for a, b, c_, d in [
        ("CrowdStrike 併購：交割失敗、條款調整（CRWD 發行股數超過 20% 時降低比例並補現金）或延期（外部期限 2027-11-23，可延至 2028-02-23）", "否（獨立經營口徑）", "無可觀察量化；現價已混入交易預期", "反壟斷審查進度、ZS 與 CRWD 股價比、股東投票"),
        ("前五大通路夥伴及其關係企業占 FY2026 營收 31%（FY2025 28%）", "Sens（tail_dist 通路集中事件）", "單一夥伴占比未揭露", "10-K 通路集中度揭露"),
        ("可轉債（2028 Notes，本金 1,725，轉換價 439.52）價外；轉換價高於現價，不計股數，視為債務", "以本金視為債務", "若股價大幅上漲則稀釋", "票據公允價值與轉換價差"),
        ("收購整合（Red Canary 等）與 AI 安全新創併購失敗", "否", "無可觀察量化", "有機 ARR 年增、併購費用、員工數"),
        ("AI 原生競爭或雲端／模型商內建基礎零信任功能，價格侵蝕高於基準", "情境 C", "無直接量測", "ARR 淨新增、模組加購、同業價格公告"),
        ("股票薪酬占營收近乎持平（約 25%）而 GAAP 淨損長期未轉正，標準 DCF 對 SBC 費用化極敏感；v0.2 起延伸期（FY2033–FY2037）SBC 占營收向成熟同業區間收斂（sbc_term 8%–15%，Analogy；公司自身 FY2024 起持平，FY2022–FY2024 曾降約 14 個百分點）", "Sens（sbc_pct、sbc_dn、sbc_term、sbc_conv、sbc_cash、ext_on）與 DCF 加回對照", "收斂只有同業類比；撤回方式 sbc_conv＝0 或 ext_on＝0", "SBC 占營收與稀釋股數走勢；non-GAAP 營業利益率是否隨 SBC 占比下降而下降"),
    ]:
        row("risk", [a, b, c_, None, None, d, None])
    ws.column_dimensions["A"].width = 78
    for c in "BCDE": ws.column_dimensions[c].width = 18
    ws.column_dimensions["F"].width = 60; ws.column_dimensions["G"].width = 60
    for rr in range(3, r):
        for cc in range(1, 9):
            cell = ws.cell(rr, cc)
            if isinstance(cell.value, str) and "{r}" in cell.value: cell.value = cell.value.replace("{r}", str(rr)).replace("{rm2}", str(rr - 2))
    return RC


# ====================================================================== 案例
def val(x, key=None):
    if x is None: return None
    if isinstance(x, (int, float)): return float(x)
    if isinstance(x, str) and x in ("=rel_med", "=rel_lo", "=rel_hi"):
        return {"=rel_med": RELG["geo_base"], "=rel_lo": RELG["sens"]["low"], "=rel_hi": RELG["sens"]["high"]}[x]
    if isinstance(x, str) and x.startswith("="):
        return float(eval(x[1:], {"MEDIAN": lambda *a: sorted(a)[len(a) // 2] if len(a) % 2 else sum(sorted(a)[len(a)//2-1:len(a)//2+1]) / 2}))
    return None

def make_cases():
    out = []
    SKIP = {"cons_tp"}
    for it in IN:
        if it[0] == "sec": continue
        k, item, unit, lo, base, hi, *_ = it
        if k in SKIP: continue
        lov, hiv = val(lo, k), val(hi, k)
        try: bv = val(base, k)
        except Exception: bv = None
        if k in ("nm_0", "sbc_pct", "amort_run", "ysd", "dep_pct", "cx_pct", "beta", "ptax"):
            H = {kk: vv for kk, _, _, vv, *_ in HIST}
            bv = {"nm_0": H["ngebit"][2026] / H["rev"][2026], "sbc_pct": (H["sbc"][2026] if SBC_RECON else H["sbcnc"][2026]) / H["rev"][2026], "amort_run": 4 * (12.604 if Q1ON else 12.28), "ysd": None,
                  "dep_pct": H["dep"][2026] / H["rev"][2026],
                  "ptax": (0.0 if SBC_RECON else (H["sbc"][2026] - H["sbcnc"][2026]) / H["rev"][2026]),
                  "cx_pct": sum((H["cx"][y] + H["csw"][y]) / H["rev"][y] for y in (2024, 2025, 2026)) / 3,
                  "beta": (0.67 * 0.84 + 0.33 + 0.67 * 0.94 + 0.33) / 2}[k]
        has_lo = lo is not None and lov != bv
        has_hi = hi is not None and hiv != bv
        if not (has_lo or has_hi): continue
        setting = f"{k} 取 {'低' if has_lo else ''}{'、' if has_lo and has_hi else ''}{'高' if has_hi else ''}值"
        if k in ("g_px", "P_tier", "ovh", "g_tok"): setting += "（高案為上界：只動成本一邊，未連動價格與路由）"
        out.append((item, k, setting, {k: lov} if has_lo else None, {k: hiv} if has_hi else None))
    b = {k: [it for it in IN if it[0] == k][0][4] for k in ("n32_B", "m32_B", "e32_B", "k32_B")}
    cs = {}
    for k in ("n32", "m32", "e32", "k32"):
        for L in "AC": cs[f"{k}_{L}"] = b[f"{k}_B"]
    out.append(("三情境 AI 參數同時取情境 B（情境分化歸零）", "scn_collapse", "n32、m32、e32、k32 的情境 A、C 都設成情境 B 的值", cs, None))
    out.append(("最樂觀疊加（費用率改善、折現率下調、終值替代法同時取）", "best_stack", "nm_up 0.02、sbc_dn 0.01、wacc_adj −0.01、tv_alt 1 同時取；只有高案，用來檢驗 DCF 偏低是否為單一輸入造成（G3 第 3 條）", None, {"nm_up": 0.020, "sbc_dn": 0.010, "wacc_adj": -0.01, "tv_alt": 1.0}))
    dbm = PSG["db_last_quarter"]["median"]
    out.append(("只加延伸期、資本支出維持 FY2032 比率（拆解用）", "ext_only_cx0", "sbc_conv 0、ext_cx 0 同時取；只有高案；拆解表「只加延伸期」一列（ext_on＝1、不收斂、資本支出維持 FY2032 比率）", None, {"sbc_conv": 0.0, "ext_cx": 0.0}))
    out.append(("端點疊加：股票薪酬終點取高（15%）且改發現金一半", "end_term15_cash", "sbc_term 0.15、sbc_cash 0.5 同時取；只有高案；兩個區間端點一起取，用來檢驗評等跨級是否由單一輸入造成；情境 C 的企業價值為負（取下限 0）", None, {"sbc_term": 0.15, "sbc_cash": 0.5}))
    out.append(("端點疊加：改發現金一半且資本支出不收斂", "end_cash_cx0", "sbc_cash 0.5、ext_cx 0 同時取；只有高案；兩個敏感度端點一起取；情境 C 的企業價值近零（約 7，DCF 取下限）", None, {"sbc_cash": 0.5, "ext_cx": 0.0}))
    out.append(("同業 P/S＝資料庫最近一季中位（對照）", "ps_db", f"7 家 ps_ 都取共用庫最近一季中位 {dbm}（季末 {PSG['db_last_quarter']['q']}）", {f"ps_{t}": dbm for t in PSG["peers"]}, None))
    sv = sorted(v for t, v in PSG["peers"].items() if t != "CRWD"); med6 = (sv[2] + sv[3]) / 2
    out.append(("同業 P/S 排除 CRWD（6 家中位；CRWD 為併購買方）", "ps_ex_crwd", f"ps_CRWD 取 {med6:.3f}（使 7 家中位數等於其餘 6 家中位數）", {"ps_CRWD": med6}, None))
    out.append(("歷史相對倍數：成長比不剔除併購（前一版做法）", "rel_raw_ma", "rel_adj 取共用庫 geo_base", None, {"rel_adj": RELG["geo_raw"]}))
    out.append(("歷史相對倍數：PS 單獨（共用庫 ps_only）", "rel_ps_only", "rel_adj 取 PS 讀數", None, {"rel_adj": RELG["sens"]["ps_only"]}))
    out.append(("歷史相對倍數：PSG 單獨（共用庫 psg_only）", "rel_psg_only", "rel_adj 取 PSG 讀數", None, {"rel_adj": RELG["sens"]["psg_only"]}))
    out.append(("價格與成本聯動（路由到便宜模型）", "cost_link", "P_tier 取 1（最低層級）且 g_px 取低值；低案＝聯動降本，高案＝層級 3 且單價不降", {"P_tier": 1.0, "g_px": -0.5}, {"P_tier": 3.0, "g_px": 0.0}))
    return out


def sens_row(key):
    """Sens 頁案例列號（案例由第 12 列起，順序同 make_cases）。"""
    return 12 + [c[1] for c in make_cases()].index(key)

# ====================================================================== Sens
def sensitivity(wb, ws, V, sens, fp, rec_tp, build_id):
    ws["A1"] = "Sens — 敏感度：一次動一個輸入，整本重算（LibreOffice）後記錄目標價；本頁為建置快照（X6），不是活公式"
    ws["A2"] = "讀法：低案、高案＝In 頁敏感度低、敏感度高欄；加權目標價＝DCF 與 Comparable（P/S）依權重加權。群組案「三情境 AI 參數同時取情境 B」說明情境分化的貢獻。每 MW 持有成本群組不適用：本模型不讀 Tokenomics 每 MW 持有成本。"
    ws["A3"] = "build_id"; ws["D3"] = build_id
    ws["A4"] = "模型狀態"
    ws["A5"] = "輸入指紋（敏感度重算時記錄；In 頁 D 至 F 欄數值合計）"; ws["D5"] = fp
    ws["A6"] = "輸入指紋（即時）"; ws["D6"] = f"=SUM(In!D4:F{INLAST})"
    ws["A7"] = "基準加權目標價（敏感度重算時記錄）"; ws["D7"] = rec_tp
    ws["A8"] = "基準加權目標價（即時）"; ws["D8"] = f"=Val!B{V['tp']}"
    ws["D4"] = '=IF(AND(ISNUMBER(D5),ISNUMBER(D7),ABS(D6-D5)<=0.000001*MAX(1,ABS(D5)),ABS(D8-D7)<0.005),"CURRENT","STALE")'
    ws["A9"] = "WACC 加減、永續成長率、β、股權風險溢酬、資本支出、終值替代法、股票薪酬占營收下降路徑、營運資金比都在下表各有一列；DCF 單法與 Comparable 單法並列；評等欄＝該案加權目標價對現價的上檔空間所屬級距（估值評等，不含收支關卡）。G13b 案：ext_on 低（撤回延伸期＝v0.1）、sbc_conv 低（只加延伸期、不收斂）、sbc_term 低／高（8%／15%）、sbc_cash 高（0.5）、ext_cx 低（資本支出維持 FY2032 比率）；組合案：只加延伸期且資本支出維持 FY2032 比率（ext_only_cx0）、sbc_term 15% 加 sbc_cash 0.5（end_term15_cash）、sbc_cash 0.5 加 ext_cx 0（end_cash_cx0）；整本重算。"
    hdr = 11
    for j, h in enumerate(["案例", "設定", "鍵", "低案加權目標價", "高案加權目標價", "低案 DCF 目標價", "高案 DCF 目標價", "低案 Comparable 目標價", "高案 Comparable 目標價", "低案評等", "高案評等"]): ws.cell(hdr, 1 + j, h).font = BOLD
    r = hdr + 1
    cases = make_cases()
    first = r
    for i, (label, key, setting, lo, hi) in enumerate(cases):
        ws.cell(r, 1, label); ws.cell(r, 2, setting); ws.cell(r, 3, key)
        if sens:
            res = sens["cases"][i]
            for j, side in enumerate(("low", "high")):
                v = res.get(side)
                if v:
                    for col, kk in ((4 + j, "tp"), (6 + j, "dcf"), (8 + j, "cmp")):
                        ws.cell(r, col, v[kk]).number_format = "#,##0.00"
        for j, colL in enumerate("DE"):
            ws.cell(r, 10 + j, f'=IF(ISNUMBER({colL}{r}),' + tier_f(f"({colL}{r}/px-1)") + ',"")')
        r += 1
    r += 1
    ws.cell(r, 1, "加權目標價相對基準（HTML 讀取）：案例目標價 ÷ 基準加權目標價 − 1").font = BOLD
    t0 = r; r += 1
    for j, h in enumerate(["案例", "低案相對基準", "高案相對基準"]): ws.cell(r, 1 + j, h).font = BOLD
    r += 1
    for i in range(len(cases)):
        src = first + i
        ws.cell(r, 1, f"=A{src}")
        ws.cell(r, 2, f'=IF(ISNUMBER(D{src}),D{src}/$D$7-1,"")').number_format = "+0.0%;-0.0%"
        ws.cell(r, 3, f'=IF(ISNUMBER(E{src}),E{src}/$D$7-1,"")').number_format = "+0.0%;-0.0%"
        r += 1
    ws.cell(r + 1, 1, "未涵蓋說明：he_all（IF_HoldEcon 四世代）不適用本模型；cons_tp 低高值只作對照，不進模型。")
    ws.column_dimensions["A"].width = 60; ws.column_dimensions["B"].width = 46
    for c in "DEFGHI": ws.column_dimensions[c].width = 16
    for c in "JK": ws.column_dimensions[c].width = 12
    ws._t0 = t0


# ====================================================================== README
def readme(wb, ws, RW, V, build_id, sens):
    R = RW["PL"]
    ws["A1"] = f"{build_id}｜Zscaler（ZS）個股模型 v{VER}｜命題（原型 P 按防護範圍計價）＋營收線 → 損益表｜FCFF DCF 與同業 P/S 各半｜獨立經營口徑（CrowdStrike 併購未入模型）"
    ws["A2"] = '="資料截止日 "&TEXT(data_date,"yyyy-mm-dd")&"；成品日 ' + VDATE[:4] + "-" + VDATE[4:6] + "-" + VDATE[6:] + '；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤；已含 CrowdStrike 併購公告的影響）；無風險利率 "&TEXT(rf_date,"yyyy-mm-dd")&"，相差 "&(NETWORKDAYS(rf_date,px_date)-1)&" 個交易日，"&IF(NETWORKDAYS(rf_date,px_date)-1>2,"逾期","未逾期")&"；同業 P/S 目標價格日 "&TEXT(ps_date,"yyyy-mm-dd")&"，各家實際價格日見 Val 頁各列，逾期者見 Recon 第 4 節；共識為 2026-11-26 資料（早於現價日，已過時，只作對照）；前瞻本益比常數（PEERS）為 2026-11 資料，只作對照"'
    rows = {}
    def put(key, f):
        r = put.r; rows[key] = r; put.r += 1
        if isinstance(f, str) and f.startswith("="):
            out_, buf, ins = [], "", False
            for ch in f:
                if ch == '"':
                    if ins:
                        out_.append("&".join('"' + buf[i:i + 180] + '"' for i in range(0, max(len(buf), 1), 180)) if len(buf) >= 200 else '"' + buf + '"'); buf = ""
                    ins = not ins
                elif ins: buf += ch
                else: out_.append(ch)
            f = "".join(out_)
        ws.cell(r, 1, f)
    put.r = 4
    _DC = json.load(open(os.path.join(HERE, "data", "decomp_v03.json"), encoding="utf-8")) if os.path.exists(os.path.join(HERE, "data", "decomp_v03.json")) else None
    def _g(step, k): return _DC.get(step, {}).get(k, float("nan")) if _DC else float("nan")
    def _pc(x): return ("%+.1f%%" % (x * 100)).replace("-", "\u2212")
    def _n2(x): return "%.2f" % x
    K = {}
    if _DC:
        K["pv_tp"], K["pv_dcf"], K["pv_up"], K["pv_px"] = _n2(_g("prev", "tp")), _n2(_g("prev", "dcf")), _pc(_g("prev", "up")), _n2(_g("prev", "px"))
        K["pxch"] = _pc(_g("final", "px") / _g("prev", "px") - 1)
        K["fin_px"] = _n2(_g("final", "px"))      # 2026-12-13：版本拆解用 v0.3 建置當時的現價（每週換價後現價會變，拆解不跟著變）
        K["tpch"] = _pc(_g("final", "tp") / _g("prev", "tp") - 1)
        K["pxonly_up"] = _pc(_g("mkt_px", "up")); K["pxonly_tp"] = _n2(_g("mkt_px", "tp"))
        K["mkt_up"], K["mkt_tp"], K["mkt_dcf"] = _pc(_g("mkt", "up")), _n2(_g("mkt", "tp")), _n2(_g("mkt", "dcf"))
        K["tp_oldpx"] = _pc(_g("final", "tp") / _g("prev", "px") - 1)
        K["fin_up"], K["fin_tp"], K["fin_dcf"] = _pc(_g("final", "up")), _n2(_g("final", "tp")), _n2(_g("final", "dcf"))
        K["chain"] = ("前一版 " + K["pv_tp"] + "／" + K["pv_dcf"] + "／" + K["pv_up"] + "（" + _DC["prev"]["rating"] + "）→ 終值改年底 " + _n2(_g("tv", "tp")) + "／" + _n2(_g("tv", "dcf")) + "／" + _pc(_g("tv", "up"))
            + " → 股票薪酬統一現金流量表口徑（不含雇主薪資稅）" + _n2(_g("sbc0", "tp")) + "／" + _n2(_g("sbc0", "dcf")) + "／" + _pc(_g("sbc0", "up")) + " → 另列雇主薪資稅 ptax（占營收 0.588%；此步影響單列）" + _n2(_g("sbc", "tp")) + "／" + _n2(_g("sbc", "dcf")) + "／" + _pc(_g("sbc", "up"))
            + " →（以下各項各自單獨加在上一步，非累加）只換現價 " + _n2(_g("mkt_px", "tp")) + "／" + _n2(_g("mkt_px", "dcf")) + "／" + _pc(_g("mkt_px", "up")) + "（" + _DC["mkt_px"]["rating"] + "）；只換無風險利率 " + _n2(_g("mkt_rf", "tp")) + "／" + _n2(_g("mkt_rf", "dcf")) + "／" + _pc(_g("mkt_rf", "up"))
            + "；只換同業 P/S " + _n2(_g("mkt_ps", "tp")) + "／" + _n2(_g("mkt_ps", "dcf")) + "／" + _pc(_g("mkt_ps", "up"))
            + " → 三項市場輸入合併 " + K["mkt_tp"] + "／" + K["mkt_dcf"] + "／" + K["mkt_up"] + "（" + _DC["mkt"]["rating"] + "）→ 滾入 FY2027 Q1（本版）" + K["fin_tp"] + "／" + K["fin_dcf"] + "／" + K["fin_up"] + "（" + _DC["final"]["rating"] + "）。格式：加權目標價／DCF 目標價／加權上檔空間（美元）")
    else:
        for _k in ("pv_tp","pv_dcf","pv_up","pv_px","pxch","fin_px","tpch","tp_oldpx","pxonly_up","pxonly_tp","mkt_up","mkt_tp","mkt_dcf","fin_up","fin_tp","fin_dcf","chain"): K[_k] = "N/A"
    v = lambda k, c="B": f"Val!{c}{V[k]}"
    tx = lambda ref, f: f'TEXT({ref},"{f}")'
    SR = {k_: sens_row(k_) for k_ in ("ext_on", "sbc_conv", "sbc_term", "sbc_cash", "ext_cx", "ext_only_cx0", "end_term15_cash", "end_cash_cx0")}
    pl = lambda col, k: f"PL!{col}{R[k]}"
    sv = lambda k_, col: f"Sens!{col}{SR[k_]}"
    upx = lambda k_, col: 'TEXT(Sens!' + col + str(SR[k_]) + '/px-1,"+0.0%;-0.0%")'
    sw = lambda k_, col: 'TEXT(Sens!' + col + str(SR[k_]) + ',"0.00")'
    RV = lambda k_: 'RevDCF!B{' + k_ + '}'
    put("hero", '="評等"&' + v("vrate") + '&"是獨立經營口徑：加權目標價 "&' + tx(v("tp"), "0") + '&" 美元，來自兩個方向相反的方法平均（DCF "&' + tx(v("tpdcf"), "0") + '&"、同業比較 "&' + tx(v("tpcmp"), "0") + '&"）。ZS 已簽約由 CrowdStrike 換股收購，每股換 "&TEXT(dl_ratio,"0.000")&" 股 CRWD，股價跟著 CRWD 走。按 "&TEXT(dl_p,"0%")&" 交割機率加權：CRWD 用市價是 "&' + tx(v("dmt"), "0") + '&" 美元、"&' + v("dmr") + '&"；用本庫 CrowdStrike 模型目標價是 "&' + tx(v("dtt"), "0") + '&" 美元、"&' + v("dtr") + '&"。"')
    put("rec", '="上檔空間 "&' + tx(v("up"), "+0%;-0%") + '&"：DCF 貢獻 "&' + tx(v("attr_d"), "+0%;-0%") + '&"、同業中位倍數 "&' + tx(v("attr_c1"), "+0%;-0%") + '&"、歷史相對倍數調整 "&' + tx(v("attr_c2"), "+0%;-0%") + '&"（三段相加）。DCF（RONIC＝WACC）假設無持續競爭優勢，Comparable 以同業倍數隱含優勢延續，兩法假設相反。失效條件：費用率、同業估值與併購結果。"')
    put("t1", '="命題：AI 讓零信任與資安的受保護範圍從人與端點擴大到代理（非人類流量），ARR ＝ 受保護單位 × 每單位營收；問的是 AI 帶來的營收增量，能否大於定價侵蝕與推論成本。"')
    put("t2", '="營收線：單一應報導分部、單一營收線（合併營收）；地理（美國、EMEA、亞太、其他）為揭露細項，不建模。命題模組驅動 ARR，營收＝年初年末 ARR 平均 × 轉換率。"')
    put("t3", '="未做先驗（工作單 G 節：先驗跳過）；單位數、每單位年價、模組數公司不揭露，只作比例尺（Assumed）。"')
    put("a1", '="問題一：AI 增量是否大於侵蝕與推論成本？答：情境 B 下 FY2032 AI 淨效果（增量 − 侵蝕 − 推論成本）為 "&TEXT(PL!K' + str(R["ainet"]) + ',"#,##0")&" 百萬美元（情境 A "&TEXT(PL_A!K' + str(R["ainet"]) + ',"#,##0")&"、情境 C "&TEXT(PL_C!K' + str(R["ainet"]) + ',"#,##0")&"）；推論成本增量占營業成本的 "&TEXT(PL!K' + str(R["infsh"]) + ',"0.00%")&"，約為 AI 營收增量的一成，結果主要由代理單位數、加購與侵蝕三個 Assumed 決定，推論成本是次要項。"')
    put("a2", '="問題二：現價要求什麼？答：DCF 單法下，"&RevDCF!B{note}&"現價隱含 EV 為 FY2027E 營收的 "&TEXT(RevDCF!B{evs},"0.0")&" 倍。這是模型輸出，不是獨立證據；現價另含併購交易預期。"')
    put("a3", '="問題三：與公司舊指引（已於 2026-11-23 撤回）的差距？答：模型 FY2027 營收 "&TEXT(PL!F' + str(R["rev"]) + ',"#,##0")&"，"&Recon!F{rev}&"；Non-GAAP 營業利益 "&TEXT(PL!F' + str(R["ngebit"]) + ',"#,##0")&"，"&Recon!F{ngop}&"；年底 ARR "&TEXT(PL!F' + str(R["ARR"]) + ',"0.00")&" 十億美元，"&Recon!F{arr}&"。舊指引只作歷史對照，不校準。"')
    put("o1", '="1. 評等"&' + v("vrate") + '&"：兩法方向相反，不是有把握的中立。DCF "&' + tx(v("tpdcf"), "0") + '&"（股票薪酬全額當費用）、同業比較 "&' + tx(v("tpcmp"), "0") + '&" 美元（P/S 不看股票薪酬），平均 "&' + tx(v("tp"), "0.00") + '&"，上檔 "&' + tx(v("up"), "+0.0%;-0.0%") + '&"。最弱的輸入是相對倍數 "&TEXT(rel_use,"0.00")&"（回到歷史水準的假設，現行只有 "&TEXT(px*sh_out/ttm_rev/ps_med,"0.00")&"）：低於 "&' + tx(v("brk"), "0.00") + '&" 就是放空。同業中位剛好是 "&' + v("medwho") + '&" 一家的倍數。"')
    put("o2", '="2. DCF 對股票薪酬最敏感：FY2032 占營收 "&TEXT(RevDCF!B{sbc},"0.0%")&"，延伸期向 "&TEXT(sbc_term,"0.0%")&" 收斂（同業類比；公司自身 FY2024 起持平，FY2022–FY2024 曾降約 13 個百分點（現金流量表口徑）；明確期已假設每年降 "&TEXT(sbc_dn*100,"0.0")&" 個百分點），DCF "&' + tx(v("tpdcf"), "0.00") + '&" 美元（不收斂 "&' + sw("sbc_conv", "F") + '&"，不含延伸期 "&' + sw("ext_on", "F") + '&"）；加回讀數 "&' + tx(v("tpsb"), "0") + '&" 美元只作對照。"')
    put("o3", '="3. 營收成長含併購：FY2026 ARR 年增 "&TEXT(Recon!B{orgg},"0.0%")&"，不含 Red Canary 年增 "&TEXT(Recon!B{org},"0.0%")&"；模型 FY2027 營收 "&TEXT(PL!F' + str(R["rev"]) + '/1000,"0.00")&" 十億美元。"')
    put("o4", '="4. Comparable 主腿為同業 P/S：中位 "&TEXT(ps_med,"0.00")&" 倍（7 家含 CRWD，價格日見 Val 頁各列；見 Recon 第 4 節）× 歷史相對倍數 "&TEXT(rel_med,"0.00")&"（PS 讀數 "&TEXT(rel_ps,"0.00")&"、PSG 讀數 "&TEXT(rel_psg,"0.00")&"取幾何平均；Sens "&TEXT(rel_lo,"0.00")&"–"&TEXT(rel_hi,"0.00")&"）；前瞻本益比只作對照。"&IF(rel_div=1,"兩讀數差異超過 30%（ZS 成長高於同業，歷史 P/S 相對同業低於 1）。","")&"DCF 與 Comparable 假設相反，加權值是折衷。"')
    put("o5", '="5. AI 推論成本是次要項：FY2032 推論成本增量（市場價）占營業成本 "&TEXT(PL!K' + str(R["infsh"]) + ',"0.00%")&"；全成本對照占 "&TEXT(PL!K' + str(R["infsh2"]) + ',"0.000%")&"。可證偽：毛利率走勢（FY2026 GAAP "&TEXT(1-h_cogs_26/h_rev_26,"0.0%")&"）。"')
    put("drv", '="驅動因子：營收＝年初年末 ARR 平均 × 轉換率；ARR＝受保護單位 × 每單位營收（R0 ×（1 − 侵蝕 ＋ 加購 ＋ 代理單位數 × 代理單價比））；受保護單位數年增由 FY2027 的 "&TEXT(gu_27,"0%")&" 線性降至 FY2032 的 "&TEXT(gu_32,"0%")&"（Assumed）。"')
    put("ver", '="v' + VER + '（2026-12-24）：(1) 同業比較每股改除以目標時點基本股數（前版除以含未歸屬 RSU 的稀釋股數，與 P/S 的市值口徑不符）；(2) 相對倍數夾在本公司近 20 季範圍內（本版未觸界）；(3) Val 頁新增併購加權對照：交割換到 1.135 股 CRWD，CRWD 用市價與本庫模型目標價各算一次；目標價與評等仍是獨立經營口徑；(4) 公司已於 2026-11-23 撤回 FY2027 指引（前版誤記為新指引未取得），Recon 改標歷史對照；(5) 並列其他同業組合與現行相對倍數的結果。逐項影響見 software_ai/zscaler/README.md。前版：v0.3（2026-12-03）全批換價、終值改年底、股票薪酬統一現金流量表口徑、滾入 FY2027 Q1；v0.2（2026-12-02）延伸期 FY2033–FY2037 與股票薪酬收斂；v0.1（2026-11-29）首版。"')
    put("dx", '="合理性關卡診斷（G3 第 3 條）：DCF 目標價 "&' + tx(v("tpdcf"), "0") + '&" 美元為現價的 "&TEXT(' + v("tpdcf") + '/' + v("px") + ',"0%")&"，評等"&' + v("vrate") + '&"。結論見 README.md「G3 合理性關卡診斷」：以下為活公式數字。(1) 企業價值情境 B "&TEXT(' + v("d_ev", "C") + ',"#,##0")&" 百萬美元（情境 C 原始 "&TEXT(' + v("d_ev", "D") + ',"#,##0")&"，加權用 "&TEXT(' + v("d_evf", "D") + ',"#,##0")&"）；FY2027 營收"&Recon!F{rev}&"、營業利益"&Recon!F{ngop}&"；(2) 最樂觀疊加案 DCF 目標價 "&TEXT(IFERROR(INDEX(Sens!G:G,MATCH("best_stack",Sens!C:C,0)),0),"0")&" 美元；(3) 反向 DCF："&RevDCF!B{note}&"(4) Comparable（P/S）"&' + tx(v("tpcmp"), "0") + '&" 美元；(5) 現價隱含併購預期（見 Recon 6b）。"')
    put("ev", '="CrowdStrike 全股票併購事件（2026-11-23 公告，未交割，不入模型）：每 1 股 ZS 換 "&TEXT(dl_ratio,"0.000")&" 股 CRWD；以 "&TEXT(px_date,"yyyy-mm-dd")&" CRWD 收盤 "&TEXT(dl_crwd,"0.00")&" 計隱含 "&TEXT(dl_ratio*dl_crwd,"0.00")&" 美元，現價 "&TEXT(px,"0.00")&" 對隱含價值折讓 "&TEXT(1-px/(dl_ratio*dl_crwd),"0.0%")&"；公告價值 "&TEXT(dl_val,"0.00")&" 美元（2026-11-20 CRWD 收盤）。ZS 付 CRWD 終止費 "&TEXT(dl_fee,"#,##0")&" 百萬美元（特定情形）。現價已混入交易預期，CRWD 也是同業之一（Sens 有排除 CRWD 案）；模型目標價是獨立經營價值，不是交易結果的預測。"')
    put("bn", "併購進行中：股價跟著 CrowdStrike 走；評等只回答「ZS 自己值多少」，不代表併購後的看法")
    put("dq", '="併購錨定價格量化（Recon 6b；加權結果見 Val 頁併購加權對照）：(a) 對未受干擾價格 "&TEXT(dl_unaff,"0.00")&"（ZS 2026-11-20）的上檔 "&TEXT(Recon!B{d7},"+0.0%;-0.0%")&"，評等"&Recon!B{d8}&"（對現價 "&TEXT(px,"0.00")&" 的上檔 "&TEXT(Val!B' + str(V["up"]) + ',"+0.0%;-0.0%")&"，評等"&Val!B' + str(V["vrate"]) + '&"）；(b) 交割路徑價值：1.135 × CRWD "&TEXT(px_date,"yyyy-mm-dd")&" 收盤 "&TEXT(dl_crwd,"0.00")&" ＝ "&TEXT(Recon!B{d2},"0.00")&"，1.135 × CRWD 個股模型現行成品加權目標價（建置時讀取）"&TEXT(dl_crwd_tp,"0.00")&" ＝ "&TEXT(Recon!B{d9},"0.00")&"；(c) 損益兩平交割機率＝（現價 − 獨立價值）÷（交割路徑價值 − 獨立價值），獨立價值取本模型加權目標價 "&TEXT(Val!B' + str(V["tp"]) + ',"0.00")&"：讀數 b1 為 "&IF(ISNUMBER(Recon!B{d10}),TEXT(Recon!B{d10},"0%"),"N/M")&"，讀數 b2 為 "&IF(AND(ISNUMBER(Recon!B{d11}),Recon!B{d11}>=0,Recon!B{d11}<=1),TEXT(Recon!B{d11},"0%"),"無解（現價高於兩個價值）")&"；(d) 交易期間放空 ZS 大致等於放空 1.135 股 CRWD 再加價差風險。"')

    put("g13", '="G13b 延伸期與股票薪酬收斂（專案負責人 2026-12-02 決定，v0.2 引入；本版沿用）：明確期（至 FY2032）不動，新增 5 年延伸期 FY2033–FY2037（In 頁 ext_on）：營收年增由 FY2032 的 "&TEXT(' + pl("K", "yoy") + ',"0.0%")&" 線性降到永續成長率 "&TEXT(g,"0.0%")&"（FY2037 營收年增 "&TEXT(' + pl("P", "yoy") + ',"0.0%")&"）；股票薪酬（現金流量表口徑）占營收由 FY2032 的 "&TEXT(' + pl("K", "sbcp") + ',"0.0%")&" 線性收斂到 sbc_term "&TEXT(sbc_term,"0.0%")&"（成熟同業區間 8%–15% 的中點，Analogy）；GAAP 營業利益率由 FY2032 的 "&TEXT(' + pl("K", "ebitgm") + ',"0.0%")&" 升到 FY2037 的 "&TEXT(' + pl("P", "ebitgm") + ',"0.0%")&"（情境 B）。證據邊界：(1) 收斂只有 2 家同業類比（Adobe、HubSpot）；本公司自身占比（現金流量表口徑）FY2022–FY2026 為 37.5%、27.5%、24.3%、24.7%、24.5%，FY2024 起持平（FY2022–FY2024 曾降約 13 個百分點），明確期已假設每年降 "&TEXT(sbc_dn*100,"0.0")&" 個百分點（sbc_dn，Assumed）；(2) 延伸期內 non-GAAP 營業利益率鎖在 FY2032 水準、占比下降的部分全數變成 GAAP 營業利益（sbc_cash＝0），皆為 Assumed；(3) 區間 8%–15% 由專案負責人指定。拆解（DCF 目標價／加權目標價，美元；評等；本版輸入下重算）：不含延伸期（ext_on＝0）"&' + sw("ext_on", "F") + '&"／"&' + sw("ext_on", "D") + '&"（"&' + sv("ext_on", "J") + '&"）→ 只加延伸期、資本支出維持 FY2032 比率（sbc_conv＝0、ext_cx＝0）"&' + sw("ext_only_cx0", "G") + '&"／"&' + sw("ext_only_cx0", "E") + '&"（"&' + sv("ext_only_cx0", "K") + '&"）→ 加延伸期與資本支出規則（sbc_conv＝0、ext_cx＝1）"&' + sw("sbc_conv", "F") + '&"／"&' + sw("sbc_conv", "D") + '&"（"&' + sv("sbc_conv", "J") + '&"）→ 基準（收斂到 "&TEXT(sbc_term,"0.0%")&"）"&' + tx(v("tpdcf"), "0.00") + '&"／"&' + tx(v("tp"), "0.00") + '&"（"&' + v("vrate") + '&"，上檔 "&' + tx(v("up"), "+0.0%;-0.0%") + '&"，距 −25% 邊界 "&TEXT(' + v("bdist") + ',"0.0")&" 個百分點）。收斂到 15%／8%：DCF "&' + sw("sbc_term", "G") + '&"／"&' + sw("sbc_term", "F") + '&"、加權 "&' + sw("sbc_term", "E") + '&"／"&' + sw("sbc_term", "D") + '&"；一半改發現金薪酬（sbc_cash＝0.5）DCF "&' + sw("sbc_cash", "G") + '&"、加權 "&' + sw("sbc_cash", "E") + '&"；資本支出維持 FY2032 比率（ext_cx＝0）DCF "&' + sw("ext_cx", "F") + '&"、加權 "&' + sw("ext_cx", "D") + '&"。三情境 DCF 企業價值 A／B／C（US$M，原始讀數）：不含延伸期 "&TEXT(PL_A!C' + str(R["pvx"]) + '+PL_A!C' + str(R["pvtv0"]) + ',"#,##0")&"／"&TEXT(PL!C' + str(R["pvx"]) + '+PL!C' + str(R["pvtv0"]) + ',"#,##0")&"／"&TEXT(PL_C!C' + str(R["pvx"]) + '+PL_C!C' + str(R["pvtv0"]) + ',"#,##0")&" → 基準 "&' + tx(v("d_ev", "B"), "#,##0") + '&"／"&' + tx(v("d_ev", "C"), "#,##0") + '&"／"&' + tx(v("d_ev", "D"), "#,##0") + '&"；排序 "&IF(AND(' + v("d_ev", "B") + '>=' + v("d_ev", "C") + ',' + v("d_ev", "C") + '>=' + v("d_ev", "D") + '),"A ≥ B ≥ C，與情境好壞一致","與情境好壞不一致（見 PL 頁）")&"；永續價值占 EV（情境 B）不含延伸期 "&TEXT(PL!C' + str(R["pvtv0"]) + '/(PL!C' + str(R["pvx"]) + '+PL!C' + str(R["pvtv0"]) + '),"0.0%")&" → 基準 "&TEXT(' + v("d_tvsh", "C") + ',"0.0%")&"，但 FY2033 起（延伸期加永續價值）占 EV "&TEXT(RevDCF!B{shx},"0.0%")&"，明確期只貢獻其餘；終值占比下降不代表對遠期的依賴降低。"')
    put("g13b", '="資本支出（工程決定，工作單 1.2 第 5 點定稿）：延伸期占營收由 FY2032 比率 c32 線性走到 FY2037 目標 c37（可升可降）；c37＝折舊占營收＋FY2037 營運資金淨流入占營收＋(g÷RONIC)×FY2037 NOPAT÷營收。情境 B：c32 "&TEXT(' + pl("K", "cxx") + '/' + pl("K", "rev") + ',"0.0%")&"、c37 "&TEXT(PL!C' + str(R["c37"]) + ',"0.0%")&"，FY2037 FCFF ÷ NOPAT＝"&TEXT(PL!C' + str(R["fn37"]) + ',"0.000")&"（等於 1 − g÷RONIC，與永續價值公式的再投資率一致，FY2037 到終值年沒有斷點）。營運資金：本規則已把 FY2037 營運資金流入併入 c37，延伸期營運資金不另設收斂（前一版核對指出的 FY2037 FCFF 高於 NOPAT 的斷點由此消除）。偏向：此規則假設 FY2037 淨再投資剛好等於 g÷RONIC×NOPAT，沒有證據可比，屬 Assumed；ext_cx＝0 讀數見上（DCF "&' + sw("ext_cx", "F") + '&"、加權 "&' + sw("ext_cx", "D") + '&"）。可撤回：In 頁 sbc_conv 改 0（不收斂）、ext_cx 改 0、ext_on 改 0（回到 v0.1 口徑；Sens 對應案）。股票薪酬加回對照 DCF "&' + tx(v("tpsb"), "0") + '&" 美元含 FY2037 年底終值的加回，與 CrowdStrike 樣板（不含終值）口徑不同，跨模型比較時勿直接相比。"')
    put("rk0", '="評等穩健度：評等"&' + v("vrate") + '&"，距最近評等邊界 "&TEXT(' + v("bdist") + ',"0.0")&" 個百分點。"&"按併購條件加權：CRWD 用市價 "&' + tx(v("dmt"), "0") + '&" 美元（"&' + v("dmr") + '&"），用本庫 CrowdStrike 模型目標價 "&' + tx(v("dtt"), "0") + '&" 美元（"&' + v("dtr") + '&"）。股票薪酬不收斂時加權 "&' + sw("sbc_conv", "D") + '&"（"&' + sv("sbc_conv", "J") + '&"）。"')
    put("rk", '="評等穩健度細節：(1) 評等由兩法平均得到，權重與相對倍數最要緊。(2) 依據等級：現價 Verified；目標價承重為延伸期收斂目標（Analogy，2 家同業類比，公司自身 FY2024 起持平）與 non-GAAP 營業利益率鎖在 FY2032 水準、資本支出規則（Assumed）。(3) 不收斂的讀法：加權 "&' + sw("sbc_conv", "D") + '&"（上檔 "&' + upx("sbc_conv", "D") + '&"，"&' + sv("sbc_conv", "J") + '&"）。(4) 區間兩端：sbc_term 8% 加權 "&' + sw("sbc_term", "D") + '&"（"&' + sv("sbc_term", "J") + '&"）、15% 加權 "&' + sw("sbc_term", "E") + '&"（"&' + sv("sbc_term", "K") + '&"）。(5) 兩個端點一起取（整本重算）：sbc_term 15% 加 sbc_cash 0.5 加權 "&' + sw("end_term15_cash", "E") + '&"（上檔 "&' + upx("end_term15_cash", "E") + '&"，"&' + sv("end_term15_cash", "K") + '&"）；sbc_cash 0.5 加 ext_cx 0 加權 "&' + sw("end_cash_cx0", "E") + '&"（上檔 "&' + upx("end_cash_cx0", "E") + '&"，"&' + sv("end_cash_cx0", "K") + '&"）。(5b) 兩案的情境 C 企業價值為負或近零，DCF 取下限。(6) 成立條件（靜態值，整本重算反解，其餘輸入為基準時有效；RevDCF 頁）：' + ("回到中立需加權上檔不低於 −25%：" if thr_side(sens) == "below" else "加權上檔跌破 −25% 需：") + thr_clause(sens, "px", "th4", "0.00", "現價", "不高於", "高於") + '、或' + thr_clause(sens, "sbc_term", "th1", "0.0%", "sbc_term ", "不高於", "高於", '（基準 "&TEXT(sbc_term,"0.0%")&"，區間 8%–15%）') + '、或' + (thr_clause(sens, "sbc_cash", "th2", "0.0%", "sbc_cash ", "不高於", "高於") if ((sens or {}).get("thr") or {}).get("sbc_cash") and ((sens or {}).get("thr") or {})["sbc_cash"]["x"] >= 0 else "sbc_cash 單獨調整不會跨過邊界（比例不能小於 0）") + '（基準 0）、或' + thr_clause(sens, "rel_adj", "th3", "0.000", "rel_adj ", "不低於", "低於") + '；兩者同時偏離時門檻更低，見 (5)。(7) 重判觸發點：FY2027 Q2 財報起股票薪酬占營收連兩季高於 27.5%（Sens 高值）、CRWD 模型目標價、non-GAAP 營業利益率是否隨股票薪酬下降、CRWD 收盤與併購交割進度、同業 P/S 中位數。"')
    r = put.r + 1
    ws.cell(r, 1, "不適用與未做項目（工作單 G 節）").font = BOLD; r += 1
    for t in ["不適用：Wattonomics 對照與自用算力——理由：ZS 不自建算力，推論成本以向模型商購買的市場價計（Tokenomics 快照，只讀）。",
              "不適用：Tokenomics 每 MW 持有成本（IF_HoldEcon）群組與 he_all 案——理由：本模型不讀每 MW 成本。",
              "不適用：三層協調（Coord 頁、C0、兩讀數）——理由：非 Siliconomics 覆蓋。",
              "不適用：分部加總（SOTP）——理由：單一應報導分部、單一營收線；Comparable 以合併營收與同業中位 P/S。",
              "不適用：收支模組之外的融資瀑布——理由：淨現金為正（現金與短期投資 3.5 十億美元，可轉債本金 1.7 十億美元），不以新債補缺口。",
              "未做：先驗（工作單 G 節：先驗跳過）。",
              "與 unit_economics 的差異：本模型的成本不隨價格侵蝕下降（侵蝕不減成本）；推論成本與 AI 增量取相對 FY2026 的差。",
              "承重 Assumed 與可證偽指標：(1) 受保護代理單位數與加購（n32、m32）——可證偽：公司揭露非人類流量產品營收或客戶採用；(2) 價格侵蝕（e32）——ARR 淨新增與毛利率；(3) 核心 Non-GAAP 營業利益率改善與股票薪酬占營收——FY2027 Q2（2027-01-31 季末）財報起逐季重判；FY2027 Q1 已滾入，公司已撤回指引；(4) 延伸期終點股票薪酬占營收 sbc_term（Analogy，8%–15%，只有 2 家同業類比；公司自身 FY2024 起持平，FY2022–FY2024 曾降約 13 個百分點）與延伸期 non-GAAP 營業利益率鎖在 FY2032 水準（Assumed）——可證偽：FY2028 起 SBC 占營收是否下降、non-GAAP 營業利益率是否隨之下降（sbc_cash）。",
              "公司指標與模型參數的差異：ARR 為公司自訂 KPI（含 Red Canary），模型以其為 FY2026 錨點並標 Interested-party；FCF 採公司定義（OCF − 資本支出 − 資本化軟體），與模型同口徑。",
              "併購未入模型：CrowdStrike 交易（全股票；外部期限 2027-11-23，可延至 2028-02-23）；交割機率沒有監管或表決結果可佐證，故目標價用獨立經營口徑，按交割機率加權的結果另列在 Val 頁併購加權對照。"]:
        ws.cell(r, 1, t); r += 1
    res = {"note": RW_REV["note"], "m1": RW_REV["m1"], "mh": RW_REV["mh"], "shx": RW_REV["shx"], "th1": RW_REV["th1"], "th2": RW_REV["th2"], "th3": RW_REV["th3"], "th4": RW_REV["th4"], "evs": RW_REV["evs"], "sbc": RW_REV["sbc"], "orgg": RW_RC["orgg"], "org": RW_RC["org"], "rev": RW_RC["rev"], "arr": RW_RC["arr"], "ngop": RW_RC["ngop"], "d2": RW_RC["d2"], "d7": RW_RC["d7"], "d8": RW_RC["d8"], "d9": RW_RC["d9"], "d10": RW_RC["d10"], "d11": RW_RC["d11"]}
    for rr in range(1, r + 1):
        c = ws.cell(rr, 1)
        if isinstance(c.value, str) and "{" in c.value: c.value = re.sub(r"\{(\w+)\}", lambda m: str(res[m.group(1)]), c.value)
    ws.column_dimensions["A"].width = 160
    ws._rows = rows


def sources(ws):
    ws["A1"] = "Sources — 出處清單（逐列紀錄見 data/facts_zscaler.csv）"
    r = 3
    for k, v in SRC.items():
        ws.cell(r, 1, k); ws.cell(r, 2, v); r += 1
    for t in ["WebSearch／WebFetch 擷取日 2026-11-27 至 2026-11-29；v0.3 補：SEC EDGAR 10-Q（2026-12-03 讀取）、共用資料檔 software_ai/data 收盤；v0.4 補：2026-12-24 以網頁讀取工具再讀合併協議 8-K、聯合新聞稿與 FY2027 Q1 新聞稿，並查 SEC 申報清單到 2026-12-23（沒有 S-4、股東會日期或反壟斷結果）；合併協議全文（附件 2.1）的終止條款已讀", "software_ai/unit_economics/data/tk_snapshot.json（Tokenomics v22.0）；本模型副本 data/tokenomics_snapshot_v22.0.json"]:
        ws.cell(r, 2, t); r += 1
    ws.column_dimensions["B"].width = 160


# ====================================================================== 重算與主流程
def recalc(paths, outdir):
    os.makedirs(outdir, exist_ok=True)
    prof = os.environ.get("SWAI_LO_PROFILE") or os.path.join(SCR, "lo_profile")
    for i in range(0, len(paths), 25):
        batch = paths[i:i + 25]
        subprocess.run(["soffice", f"-env:UserInstallation=file://{prof}", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", outdir] + batch,
                       check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=dict(os.environ, LC_ALL="C.UTF-8"), timeout=900)

def read_out(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    v = wb["Val"]; lab = {str(v.cell(r, 1).value): r for r in range(1, v.max_row + 1) if v.cell(r, 1).value}
    g = lambda s: v.cell(lab[s], 2).value
    out = {"tp": g("加權目標價（DCF 與 Comparable 加權）"), "dcf": g("DCF 目標價（三情境加權）"), "cmp": g("Comparable 目標價（同業 P/S 法，三情境加權）")}
    return out, wb

def rev_solve(bwb, wd):
    """RevDCF 整本重算反解：割線法解核心 Non-GAAP 營業利益率起點 nm_0，使情境 B 的 DCF EV＝現價隱含 EV（每步整本重算）。回傳靜態值。"""
    rd = bwb["RevDCF"]
    def lab(pre):
        for r in range(1, rd.max_row + 1):
            if str(rd.cell(r, 1).value or "").startswith(pre): return rd.cell(r, 2).value
    evt = lab("現價隱含企業價值 EV"); m_cl = lab("現價隱含核心 Non-GAAP 營業利益率起點"); m_base = lab("模型核心 Non-GAAP 營業利益率"); ev_base = lab("模型 EV（情境 B）")
    def ev_at(m, tag):
        pth = os.path.join(wd, f"rv_{tag}.xlsx"); build(ov={"nm_0": m}, build_id="REVSOLVE").save(pth)
        recalc([pth], os.path.join(wd, "rv_out"))
        wbx = openpyxl.load_workbook(os.path.join(wd, "rv_out", os.path.basename(pth)), data_only=True); v = wbx["Val"]
        for r in range(1, v.max_row + 1):
            if str(v.cell(r, 1).value or "").startswith("企業價值 EV"): return v.cell(r, 3).value
    xa, fa = m_base, ev_base - evt
    xb = m_cl; fb = ev_at(xb, "0") - evt
    for it in range(1, 9):
        if abs(fb) < 0.5: break
        xn = xb - fb * (xb - xa) / (fb - fa); xa, fa = xb, fb; xb = xn; fb = ev_at(xb, str(it)) - evt
    return {"m": xb, "ev": fb + evt, "evt": evt, "m_closed": m_cl, "resid": fb}

def thr_solve(bwb, wd, base_tp):
    """成立條件（整本重算割線反解）：其餘輸入不動，使加權目標價剛好等於現價 × 0.75（−25% 級距邊界）的 sbc_term、sbc_cash、rel_adj；現價 px 則使加權目標價剛好等於 0.75 × 該現價。回傳靜態值。"""
    v = bwb["Val"]; px = None
    for r in range(1, v.max_row + 1):
        if str(v.cell(r, 1).value or "").startswith("現價（"): px = v.cell(r, 2).value
    target = 0.75 * px
    def tp_at(ov, tag):
        pth = os.path.join(wd, f"th_{tag}.xlsx"); build(ov=ov, build_id="THRSOLVE").save(pth)
        recalc([pth], os.path.join(wd, "th_out"))
        return read_out(os.path.join(wd, "th_out", os.path.basename(pth)))[0]["tp"]
    res = {"px": px, "target": target, "base_tp": base_tp}
    rel0 = RELG["geo_base"]
    for key, xa, xb in (("sbc_term", 0.115, 0.08), ("sbc_cash", 0.0, 0.5), ("rel_adj", rel0, rel0 * 1.2), ("px", px, px * 0.97)):
        tgt = lambda x: 0.75 * x if key == "px" else target
        fa = base_tp - tgt(xa); fb = tp_at({key: xb}, key + "0") - tgt(xb)
        flat = False
        for it in range(1, 9):
            if abs(fb) < 0.005: break
            if fb == fa:      # 目標價對這個輸入已不再變動（例：SBC 再高，目標價停在邊界一側），割線法無解
                flat = True; break
            xn = xb - fb * (xb - xa) / (fb - fa); xa, fa = xb, fb; xb = xn; fb = tp_at({key: xb}, f"{key}{it}") - tgt(xb)
        # 2026-12-13：無解或沒收斂時記 None（文字改寫「單獨動此項不會跨過邊界」），不讓建置中止
        res[key] = None if (flat or abs(fb) >= 0.005) else {"x": xb, "tp": fb + tgt(xb)}
    # 基準在邊界哪一側：below＝上檔低於 −25%（條件是「回到 −25% 之上」）；above＝已在之上（條件是「跌破 −25%」）
    res["side"] = "below" if base_tp < target else "above"
    return res


def thr_side(sens):
    th = (sens or {}).get("thr") or {}
    return th.get("side") or ("below" if th.get("base_tp", 0) < th.get("target", 0) else "above")


def thr_clause(sens, key, cell, fmt, name, op_below, op_above, extra=""):
    """成立條件的一句（公式字串片段，放在 ="…" 之內）。無解時寫明單獨動此項不會跨過邊界。"""
    th = (sens or {}).get("thr") or {}
    below = thr_side(sens) == "below"
    if not th.get(key):
        return name + ("單獨調整也回不到 −25% 之上" if below else "單獨調整也不會跌破 −25%")
    return name + (op_below if below else op_above) + ' "&TEXT(RevDCF!B{' + cell + '},"' + fmt + '")&"' + extra

def input_hash():
    h = hashlib.sha256()
    for it in IN:
        h.update(repr(it).encode("utf-8"))
    h.update(TK["source"]["commit"].encode()); h.update(json.dumps(RELG, sort_keys=True).encode()); h.update(json.dumps(PSG, sort_keys=True).encode())
    return h.hexdigest()[:10]

def main():
    os.makedirs(SCR, exist_ok=True)
    bid = f"v{VER}-{input_hash()}"
    wd = os.path.join(SCR, "run"); shutil.rmtree(wd, ignore_errors=True); os.makedirs(wd)
    base = build(ov=(OVJ if STEP else None), build_id=bid); bp = os.path.join(wd, "base.xlsx"); base.save(bp)
    cases = make_cases()
    paths = [bp]; idx = []
    NOS = "--no-sens" in sys.argv or STEP
    if not NOS:
        for i, (label, key, setting, lo, hi) in enumerate(cases):
            for side, ov in (("low", lo), ("high", hi)):
                if ov:
                    p = os.path.join(wd, f"c{i:03d}_{side}.xlsx"); build(ov=ov, build_id=bid).save(p); paths.append(p); idx.append((i, side, p))
    recalc(paths, os.path.join(wd, "out"))
    bout, bwb = read_out(os.path.join(wd, "out", "base.xlsx"))
    fp = bwb["Sens"]["D6"].value
    print("基準：", bout, "fp", fp)
    if STEP:
        v = bwb["Val"]; lab = {str(v.cell(r, 1).value): r for r in range(1, v.max_row + 1) if v.cell(r, 1).value}
        print("STEP", json.dumps(dict(MKT=_mk, TV_MID=TV_MID, SBC_RECON=SBC_RECON, Q1ON=Q1ON, OV=OVJ, **bout, up=v.cell(lab["加權目標價上檔空間"], 2).value, rating=v.cell(lab["估值評等（只看上檔空間）"], 2).value, px=v.cell(lab["現價（" + PXD + " 收盤）"], 2).value)))
        return
    rvs = rev_solve(bwb, wd) if not NOS else None
    print("RevDCF 整本重算反解：", rvs)
    thr = thr_solve(bwb, wd, bout["tp"]) if not NOS else None
    print("成立條件反解：", thr)
    sens = {"base": bout, "cases": [dict() for _ in cases], "rev": rvs, "thr": thr}
    for i, side, p in idx:
        o, _ = read_out(os.path.join(wd, "out", os.path.basename(p))); sens["cases"][i][side] = o
    final = build(sens=sens, fp=fp, rec_tp=bout["tp"], build_id=bid)
    fr = os.path.join(wd, OUTNAME); final.save(fr)
    recalc([fr], os.path.join(wd, "fin"))
    os.makedirs(os.path.join(HERE, "dist"), exist_ok=True)
    for old in glob.glob(os.path.join(HERE, "dist", "*.xlsx")): os.remove(old)
    shutil.copy(os.path.join(wd, "fin", OUTNAME), os.path.join(HERE, "dist", OUTNAME))
    json.dump(sens, open(os.path.join(HERE, "data", f"sens_v{VER.replace('.', '')}_{VDATE}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("完成", OUTNAME)

if __name__ == "__main__":
    main()
