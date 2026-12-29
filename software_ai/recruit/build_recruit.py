#!/usr/bin/env python3
"""Recruit Holdings（6098）個股模型 v0.4：命題（人力替代率 × 招聘量）＋官方營收分部 → 損益 → DCF／分部 P/S 加總 → 目標價。

用法：
  python3 software_ai/recruit/build_recruit.py <raw.xlsx> [--sens sens.json] [--set key=value ...]
  （--set 只改 In 頁基準欄 E，供 sens_recruit.py 逐案整本重算用）
本版未做先驗。金額＝十億日圓，除非另註。FY 依公司命名：FY2025＝2025-04～2026-03（4 月制，以起始年命名）。
歷史數字取自 facts_recruit.py（單一來源；Q 頁複寫，data/facts_recruit.csv 同源），來源與標記逐列寫在 Q 頁。
"""
import datetime, hashlib, importlib.util, json, os, re, statistics, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import facts_recruit as FR

VER = "0.4"
BUILDDATE = datetime.date(2026, 12, 29)
FYE = datetime.date(2027, 3, 31)

# G14：市場輸入一律在建置時讀共用資料檔（不寫死、不留副本）：現價、rf（software_ai/data/tools/px.py）、同業現價 P/S、歷史相對倍數（方法 v2）。
# 下列「MKT」區塊是建置程式唯一讀市場輸入之處；匯率：FY2026 用上半年平均（fx，公司揭露），FY2027 起用現價日即期（fx_fwd，讀 FX_USDJPY）。
DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(DATA, "tools", "px.py")); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
# ---- MKT 區塊開始 ----
PXC, RFC, FXC = PX.close("RECRUIT"), PX.rf("JP"), PX.fx("USDJPY")
PXDATE = datetime.date.fromisoformat(PXC["date"])
RFDATE = datetime.date.fromisoformat(RFC["date"])
PPF = os.environ.get("RC_PEER_PS_FILE") or ("peer_ps_%s_recruit.json" % PX.DATE)     # 影響拆解用：環境變數指向較舊的同業現價檔
# ---- MKT 區塊結束 ----
PXF = "closes_%s.csv" % PX.DATE
VALDATE = PXDATE
DATADATE = datetime.date(2026, 11, 11)      # 最新財報 FY2026 Q2 發布日；2026-12-02 前無新季度實績（見 README）

args = sys.argv[1:]
OUT = args[0]
SENS = json.load(open(args[args.index("--sens") + 1], encoding="utf-8")) if "--sens" in args else None
OVR = {}
for i, a in enumerate(args):
    if a == "--set":
        k, v = args[i + 1].split("=", 1)
        OVR[k] = datetime.date.fromisoformat(v) if k.endswith("_date") else float(v)
if "px_date" in OVR:        # 影響拆解（舊現價日）：評價日跟著現價日走
    PXDATE = VALDATE = OVR["px_date"]

BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
YEL = PatternFill("solid", fgColor="FFF2CC")
HDR = PatternFill("solid", fgColor="D9EAD3")
SNAP = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKV = SNAP["source"]["version"]
tk_luna = SNAP["items"]["IF_PriceRef_Luna"]["values"]
tk_sol = SNAP["items"]["IF_PriceRef_Sol"]["values"]
tk_astra = SNAP["items"]["IF_PriceRef_Astra"]["values"]
tk_fc_luna = SNAP["items"]["IF_FullCost_Luna"]["values"]["VR200 NVL72"]["基準"]
tk_taskmult = SNAP["items"]["IF_TaskTokMult"]["values"]

RMJ = json.load(open(os.path.join(DATA, "relmult_hist", "out", "recruit.json"), encoding="utf-8"))
RM_METHOD = RMJ["method_version"].split("（")[0]
RMG = RMJ["groups"]
GN = {"hrt": "HR Technology", "stf": "Staffing", "mmt": "MMT"}
SEGS = ["hrt", "stf", "mmt"]
RMSEG = {k: RMG[GN[k]] for k in SEGS}
PSJF = json.load(open(os.path.join(DATA, "relmult_hist", "out", PPF), encoding="utf-8"))
PSJ = PSJF["companies"]["recruit"]["groups"]
PS_ASOF = datetime.date.fromisoformat(PSJF["as_of"])
PSNAMES = {"hrt": [("SEEK", "SEEK"), ("ZIP", "ZipRecruiter"), ("BZ", "Kanzhun（BOSS 直聘）"), ("NAUKRI", "Info Edge（Naukri）")],
           "stf": [("PERSOL", "Persol Holdings"), ("RANDSTAD", "Randstad"), ("MAN", "ManpowerGroup"), ("RHI", "Robert Half")],
           "mmt": [("CYBERAGENT", "CyberAgent"), ("LYCORP", "LY Corporation"), ("ZOZO", "ZOZO"), ("MERCARI", "Mercari"), ("RAKUTEN", "Rakuten Group")]}
_cur = {"SEEK": "AUD", "ZIP": "USD", "BZ": "USD", "NAUKRI": "INR", "PERSOL": "JPY", "RANDSTAD": "EUR", "MAN": "USD", "RHI": "USD",
        "CYBERAGENT": "JPY", "LYCORP": "JPY", "ZOZO": "JPY", "MERCARI": "JPY", "RAKUTEN": "JPY"}
PSROWS = []   # (分部鍵, 代號, 公司, P/S, 價格日, 幣別)
for k_, lst_ in PSNAMES.items():
    g_ = GN[k_]
    _stale = {x.split("(")[0]: datetime.date.fromisoformat(x.split("(")[1].rstrip(")")) for x in PSJ[g_]["stale"]}
    for tk_, nm_ in lst_:
        PSROWS.append((k_, tk_, nm_, float(PSJ[g_]["peers"][tk_]), _stale.get(tk_, PS_ASOF), _cur[tk_]))
PSROWS_D = {x[1]: x[3] for x in PSROWS}
PSROWS_N = {k_: [x for x in PSROWS if x[0] == k_] for k_ in SEGS}
PSDB = {k_: PSJ[GN[k_]]["db_last_quarter"]["median"] for k_ in SEGS}
# 全公司對「分部加權同業 P/S」的歷史中位（Sens 對照案）：逐季 Recruit 全公司 P/S ÷ Σ（權重 × 分部同業中位 P/S）；
# 權重＝情境 B 目標時點 TTM 分部營收（十億日圓，Val 頁 C 欄）；sens_recruit.py 會比對基準活頁簿的實際值，
# 相差 > 1%（例：每週換價後日圓匯率變動）時更新 data/co_w.json 並重建基準
CO_W = json.load(open(os.path.join(HERE, "data", "co_w.json"), encoding="utf-8"))["CO_W"]
_ser = {k_: {r_["q"]: r_ for r_ in RMG[GN[k_]]["ps_series"]} for k_ in SEGS}
_co = []
for _q_ in _ser["mmt"]:
    if all(_q_ in _ser[k_] and _ser[k_][_q_]["peer_median"] is not None for k_ in SEGS):
        _wm = sum(CO_W[k_] * _ser[k_][_q_]["peer_median"] for k_ in SEGS) / sum(CO_W.values())
        _co.append(_ser["mmt"][_q_]["company"] / _wm)
CO_MED = statistics.median(_co); CO_MIN = min(_co); CO_MAX = max(_co); CO_N = len(_co)


def _q(v, q):
    v = sorted(v); n = len(v); pos = (n - 1) * q; lo = int(pos); fr = pos - lo
    return v[lo] + (v[min(lo + 1, n - 1)] - v[lo]) * fr


PSQ = {k_: (round(_q([x[3] for x in PSROWS if x[0] == k_], 0.25), 3), round(_q([x[3] for x in PSROWS if x[0] == k_], 0.5), 3), round(_q([x[3] for x in PSROWS if x[0] == k_], 0.75), 3)) for k_ in SEGS}
PS0 = 14          # Peers 頁 P/S 表第一列
PSMED = {"hrt": 29, "stf": 30, "mmt": 31}   # Peers 頁同業中位 P/S 列

wb = openpyxl.Workbook()
wb.remove(wb.active)
S = {n: wb.create_sheet(n) for n in ["README", "In", "Q", "PL", "DCF", "Val", "Peers", "RevDCF", "Recon", "Sens", "Sources"]}

YRS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"]
C0 = 3
CL = [L(C0 + i) for i in range(10)]
ACT = CL[:3]
FC = CL[3:]


def put(ws, ref, v, font=None, fill=None, fmt=None, wrap=False):
    c = ws[ref]
    c.value = v
    if font: c.font = font
    if fill: c.fill = fill
    if fmt: c.number_format = fmt
    if wrap: c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


def FM(*parts):
    """組公式：字串＝文字常值（自動拆成 ≤200 字元的段，以 & 串接，Excel 字串常值上限 255）；('e', expr)＝運算式。"""
    out = []
    for p in parts:
        if isinstance(p, tuple):
            out.append(p[1])
        else:
            s = p.replace('"', "「")
            for i in range(0, len(s), 200):
                out.append('"' + s[i:i + 200] + '"')
    return "=" + "&".join(out)


def E(x):
    return ("e", x)


# =====================================================================================
# In 頁
# =====================================================================================
IN = S["In"]
INR = {}
IN_ROWS = []


def sec(title):
    IN_ROWS.append(("#", title))


# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, label, unit, lo, base, hi, tag, src, note="", fmt=None):
    IN_ROWS.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, note, fmt), __file__, has_src2=False))


def fv(k):
    return FR.val(k)


E26 = "決算說明 FY2026 Q2（Recruit_202703Q2_earnings_en.pdf，2026-11-11）"
E25 = "決算說明 FY2025 Q4（Recruit_202603Q4_earnings_en.html，2026-05-15）"
C26 = "FY2026 Q2 法說會逐字稿（Recruit_202703Q2_call-transcript_en，2026-11-11）"
C25 = "FY2025 Q4 法說會逐字稿（Recruit_202603Q4_call-transcript_en，2026-05-15）"
SNAPSRC = "data/tokenomics_snapshot_v22.6.json（Tokenomics v22.6，import_tokenomics.py --check 通過）"
UE = "待 unit_economics 擴充（該模型 v0.1 完成前於此自建）"
H1USD = {"us": fv("usd_us_H1FY2026"), "eu": fv("usd_eu_H1FY2026"), "jp": fv("usd_jp_H1FY2026")}
H1YOY = {"us": fv("usdyoy_us_H1FY2026"), "eu": fv("usdyoy_eu_H1FY2026"), "jp": fv("usdyoy_jp_H1FY2026")}
HRT_COST_H1 = (fv("seg_hrt_rev_H1FY2026") - fv("seg_hrt_ebs_H1FY2026")) / fv("fx_h1_26") * 1000 / 1000   # 百萬日圓 ÷（日圓/美元）＝百萬美元
HRT_COST_H0 = (fv("seg_hrt_rev_H1FY2025") - fv("seg_hrt_ebs_H1FY2025")) / fv("fx_h1_25")
TTM = lambda n: (fv(f"{n}_FY2025") - fv(f"{n}_H1FY2025") + fv(f"{n}_H1FY2026")) / 1000.0
TTM_REV, TTM_OI, TTM_COGS = TTM("rev"), TTM("oi"), TTM("cogs")
TTM_EBS = (fv("seg_cons_ebs_FY2025") - fv("seg_cons_ebs_H1FY2025") + fv("seg_cons_ebs_H1FY2026")) / 1000.0
TTM_DAX = (fv("dax_FY2025") - fv("dax_H1FY2025") + fv("dax_H1FY2026")) / 1000.0
TTM_STF_R = (fv("seg_stf_rev_FY2025") - fv("seg_stf_rev_H1FY2025") + fv("seg_stf_rev_H1FY2026")) / 1000.0
TTM_STF_E = (fv("seg_stf_ebs_FY2025") - fv("seg_stf_ebs_H1FY2025") + fv("seg_stf_ebs_H1FY2026")) / 1000.0
TTM_MMT_R = (fv("seg_mmt_rev_FY2025") - fv("seg_mmt_rev_H1FY2025") + fv("seg_mmt_rev_H1FY2026")) / 1000.0
TTM_MMT_E = (fv("seg_mmt_ebs_FY2025") - fv("seg_mmt_ebs_H1FY2025") + fv("seg_mmt_ebs_H1FY2026")) / 1000.0
TTM_PBT = TTM("pbt")
SH_IN, SH_TS, SH_TR = fv("sh_issued") / 1e6, fv("sh_treas") / 1e6, fv("sh_trust") / 1e6
CASH0, BORR0, LEASE0 = fv("cash_0930") / 1000, fv("borrow_0930") / 1000, fv("lease_0930") / 1000
NCI0 = (fv("eq_0930") - fv("eqp_0930")) / 1000
PSTAT = "Interested-party"

sec("A. 日期、現價、股數與資產負債")
inp("data_date", "資料截止日（最新財報＝FY2026 Q2，2026-11-11 發布）", "日期", None, DATADATE, None, "Derived", "公司決算說明發布日")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"software_ai/data/px/{PXF}（東證 6098 收盤，Yahoo Finance 日線）")
inp("rf_date", "無風險利率基準日", "日期", None, RFDATE, None, "Verified", f"software_ai/data/market_params_{PX.DATE}.json（JP；日本財務省 jgbcme.csv）")
inp("cons_date", "共識目標價基準日", "日期", None, datetime.date(2026, 10, 23), None, "Verified", "stockanalysis.com 統計頁頁面日期（逾期）")
inp("val_date", "評價日", "日期", None, VALDATE, None, "Derived", "同股價基準日（資產負債表為 2026-09-30，見下）")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(E6,12)", None, "Derived", "原則第 10 節第 26 條")
inp("fye", "FY2026 會計年度結束日（公司以起始年命名：FY2026＝2026-04～2027-03）", "日期", None, FYE, None, "Verified", "公司 3 月制")
inp("px", f"現價（{PXDATE.isoformat()} 收盤）", "日圓", None, PXC["close"], None, "Verified", f"software_ai/data/px/{PXF}（RECRUIT／6098.T）：{PXC['source']}", "同批統一現價檔；不另存副本")
inp("sh_out", "發行股數（含庫藏，2026-09-30）", "百萬股", None, SH_IN, None, "Verified", E26 + " p.2", "封面／股本資訊；與 stockanalysis 比對未做")
inp("sh_tsy", "庫藏股合計（2026-09-30；含信託持股）", "百萬股", None, SH_TS, None, "Verified", E26 + " p.2：直接持有 44,468,480 ＋ 信託 41,857,551", "")
inp("sh_trust", "其中：BIP／ESOP 股票交付信託持股（視同待交付的 RSU 類）", "百萬股", None, SH_TR, None, "Verified", E26 + " p.2", "")
inp("rsu_forf", "信託股不稀釋比例（1 − 預期交付比例）", "%", 0.0, 0.666, 1.0, "Assumed", "公司稀釋 EPS 加權股數 1,404.6 百萬 − 基本 1,390.6 百萬＝14.0 百萬（H1 FY2026，Derived），僅為信託股 41.9 百萬的 33%；基準取此比例（0.666），低案＝信託股全數稀釋（保守）、高案＝全不稀釋", "加權平均口徑與期末口徑不同，且稀釋量可能含信託以外項目；高低案涵蓋", "0.0%")
inp("opt_n", "選擇權、可轉債、ASR 稀釋股數（庫藏股法）", "百萬股", 0.0, 0.0, 15.0, "Derived", "有價證券報告書附註 26：流通選擇權 3,253,800 股、加權履約價 4,500 日圓；其稀釋（上半年 1.783 百萬股）已含在公司稀釋股差 14.0 百萬股內，隱含在 rsu_forf，這裡不重複加；高案 15 百萬股", "")
inp("bb_sh", "9 月 30 日後已買回股數（10–11 月）", "百萬股", None, 1.1666, None, "Verified", "Recruit 2026-12-01 自己株式取得狀況公告（11 月買回 1,138,400 股、19.489 十億日圓）；10 月下旬約 28,200 股、0.465 十億日圓", "")
inp("bb_paid", "9 月 30 日後已支付買回款（10–11 月）", "十億日圓", None, 19.954, None, "Verified", "Recruit 2026-12-01 自己株式取得狀況公告（11 月買回 1,138,400 股、19.489 十億日圓）；10 月下旬約 28,200 股、0.465 十億日圓", "股數與現金同時調整", "#,##0.000")
inp("eqinv", "非營業股權投資（2026-09-30）：公允價值股票 110.299＋權益法投資 2.047", "十億日圓", None, 112.346, None, "Verified", "半期報告書附註 11（第 30 頁）與財務狀況表", "上市 39.779、非上市 70.520；收益不在 FCFF 內", "#,##0.000")
inp("pens", "退休給付負債（2026-09-30）", "十億日圓", None, 58.818, None, "Verified", "半期報告書財務狀況表（第 16 頁）", "以稅後金額計入類債務", "#,##0.000")
inp("sh_dil", "評價日稀釋股數＝發行 − 庫藏 ＋ 信託股 ×（1 − 不稀釋比例）＋ 選擇權庫藏股法", "百萬股", None, "=@@sh_out@@-@@sh_tsy@@-@@bb_sh@@+@@sh_trust@@*(1-@@rsu_forf@@)+@@opt_n@@", None, "Derived", "DCF 與 Comparable 規格第 3 節；庫藏股已自股數扣除（含已買回），尚未買回的授權餘額不入股數（見 bb_rem）", "", "#,##0.000")
inp("sh_basic", "基本流通股數＝發行 − 庫藏（含信託）；Comparable 每股用", "百萬股", None, "=@@sh_out@@-@@sh_tsy@@-@@bb_sh@@", None, "Derived", "同業與歷史 P/S 的市值都用基本流通股數，故同業法除基本股數、DCF 除稀釋股數（規格 歷史相對倍數_PS與PSG.md 第 5 節）", "", "#,##0.000")
inp("cash0", "現金與短期金融資產（公司定義 Gross cash，2026-09-30）", "十億日圓", CASH0, fv("gcash_0930") / 1000, None, "Interested-party", "FY2026 Q2 簡報（2026-11-11）：Gross cash 9,882 億日圓；低端＝財務狀況表現金及約當現金 8,728 億日圓（Verified）", "規格第 3 節要求現金加有價證券；兩者差額約 1,150 億日圓為短期金融資產，組成未逐項取得（v0.2 只計 8,728 億日圓）")
inp("borrow0", "借款（2026-09-30；無公司債與 CP）", "十億日圓", None, BORR0, None, "Verified", E26 + " 財務狀況表", "")
inp("lease0", "租賃負債（流動＋非流動；IFRS 16，2026-09-30）", "十億日圓", None, LEASE0, None, "Verified", E26 + " 財務狀況表", "全數計入淨債務（營業與融資租賃不分），與 FCFF 的資本支出含使用權資產取得一致；租賃負債 2026-03-31 為 185.63")
inp("debt0", "有息負債（借款＋租賃負債）", "十億日圓", None, "=@@borrow0@@+@@lease0@@", None, "Derived", "上列兩項加總", "", "#,##0.000")
inp("nd0", "淨有息負債（負值＝淨現金；含期後買回款、稅後退休給付負債與非營業股權投資）", "十億日圓", None, "=@@debt0@@-@@cash0@@+@@bb_paid@@+@@pens@@*(1-@@tax@@)-@@eqinv@@", None, "Derived", "有息負債 − 現金與短期金融資產＋10–11 月買回款＋退休給付負債（稅後）− 非營業股權投資", "淨現金只進 DCF 的股權價值（P/S 主腿為股權口徑，不另加）", "#,##0.000")
inp("nci0", "非控制權益（帳面，2026-09-30）", "十億日圓", None, NCI0, None, "Derived", E26 + "：權益合計 1,841,713 − 歸屬母公司權益 1,828,771（百萬日圓）", "")
inp("nci_mult", "非控制權益估值倍數（帳面＝1）", "倍", 1.0, 1.0, 2.0, "Assumed", "金額小（約占權益 0.7%）；無獨立估值", "", "0.0")
inp("bb_rem", "庫藏股授權餘額（上限 3,500 億日圓 − 累計買回 1,976.25 億；期限至 2027-03-31）", "十億日圓", None, (fv("bb_prog") - fv("bb_cum_1031")) / 1000, None, "Derived", E26 + "：2026-10-14 變更計畫；累計至 2026-11-30", "資訊列，不進公式：DCF 視買回為價值中性（以公平價買回不改每股價值）；已買回部分已反映在庫藏股（上列）與現金（2026-09-30）；10 月買回 4.65 億日圓（28,200 股）未調整", "#,##0.000")

sec("B. 營收：HR Technology（命題模組：職缺 × 每職缺營收 ARPJ）")
inp("fx", "日圓兌美元：FY2026（公司揭露的上半年平均）", "日圓/US$", None, fv("fx_h1_26"), None, "Verified", "H1 FY2026 平均 159.2（Q1 159.38、Q2 159.19；公司簡報與決算短信）；全年沿用上半年平均", "只用於 FY2026；FY2027 起見 fx_fwd", "0.0")
inp("fx_fwd", "日圓兌美元：FY2027 起（現價日即期，假設不變）", "日圓/US$", 140, FXC["rate"], 170, "Assumed", f"software_ai/data/px/{PXF} FX_USDJPY（{FXC['date']} 收盤）；假設匯率維持現價日水準，不預測匯率；低、高為區間假設", "2026-12-24 改：原全期凍結上半年平均 159.2；與 RELX 模型一致，未來年度一律用現匯。同時影響美元收入換算與推論成本", "0.0")
inp("post26", "美國職缺數（日均付費職缺）年增：FY2026", "%", -0.05, -0.01, 0.01, "Interested-party", "公司 2026-11-11 更新的 FY2026 預期 −1%；實績 FY2025 −7%、H1 FY2026 −3%（Q2 −2%）（v0.2 基準 −2%）", "來源誘因：管理層指引", "0.0%")
inp("post27", "美國職缺數年增：FY2027", "%", -0.08, -0.01, 0.04, "Assumed", "無證據：趨穩假設；區間含再降與回升", "", "0.0%")
inp("post32", "美國職缺數年增：FY2032（FY2027→FY2032 線性）", "%", -0.02, 0.02, 0.05, "Assumed", "無證據：收斂到名目成長附近", "", "0.0%")
inp("arpj26", "美國 ARPJ（營收 ÷ 日均職缺數）年增：FY2026", "%", 0.25, 0.33, 0.40, "Interested-party", "公司 2026-11-11 更新的 FY2026 預期 +33%（與職缺 −1% 合計對應美國營收 69.7 億美元）；實績 FY2025 +17%（Q4 +25%）、H1 FY2026 +37%（Q2 +39%）（v0.2 基準 34%）", "驅動：Premium Sponsored Jobs 升級銷售與新客戶（公司說明）", "0.0%")
inp("arpj27", "美國 ARPJ 年增：FY2027", "%", 0.05, 0.12, 0.20, "Assumed", "沒有公司數字：由 FY2026 高位減速。公司指引的下半年美國營收 35 億美元只比上半年多約 1%，換算 FY2026 年底的水位只比全年平均高約 1%（Derived），所以要達到 +12%，FY2027 仍須重新加速；上緣 20% 參考 FY2025 實績 +17%，下緣 5%＝接近停滯。公司 2027-02 才給 FY2027 展望", "", "0.0%")
inp("arpj32", "美國 ARPJ 年增：FY2032（FY2027→FY2032 線性）", "%", 0.0, 0.04, 0.08, "Assumed", "無證據：收斂", "", "0.0%")
inp("arpj_shift", "ARPJ 年增整體平移（FY2027–FY2032 每年加上，百分點；反解與聯動用）", "%", -0.05, 0.0, 0.05, "Assumed", "基準 0；Sens 與 Recon 反解用", "", "0.0%")
inp("eg26", "歐洲及其他 HR Technology 美元營收年增：FY2026", "%", 0.12, 0.237, 0.32, "Interested-party", "公司 2026-11-11 指引 FY2026 歐洲及其他 25.3 億美元換算；H1 FY2026 +28.8%（美元計；含歐元升值，Verified）（v0.2 基準 24%）", "來源誘因：管理層指引", "0.0%")
inp("eg27", "歐洲及其他年增：FY2027", "%", 0.02, 0.08, 0.14, "Assumed", "無證據", "", "0.0%")
inp("eg32", "歐洲及其他年增：FY2032", "%", 0.0, 0.03, 0.06, "Assumed", "無證據：收斂", "", "0.0%")
inp("jg26", "日本 HR Technology 美元營收年增：FY2026", "%", 0.0, 0.0415, 0.06, "Interested-party", "公司 2026-11-11 指引 FY2026 日本 24.1 億美元換算；H1 FY2026 只有 +0.6%（美元計，Verified），下半年須加速到約 +8%，低端 0% 代表做不到（v0.2 基準 1%）", "來源誘因：管理層指引", "0.0%")
inp("jg27", "日本年增：FY2027", "%", -0.04, 0.02, 0.06, "Assumed", "無證據", "", "0.0%")
inp("jg32", "日本年增：FY2032", "%", 0.0, 0.02, 0.04, "Assumed", "無證據：收斂", "", "0.0%")
inp("rep_hrt_A", "情境 A：FY2032 人力替代率（企業因 AI 少招人、AI 代理取代招聘動作而流失的 HR Technology 營收占比）", "%", None, 0.04, None, "Assumed", "無證據；A＝替代小（求職與招聘仍以職缺為中介）", "", "0%")
inp("rep_hrt_B", "情境 B：FY2032 人力替代率", "%", None, 0.10, None, "Assumed", "無證據；基準", "", "0%")
inp("rep_hrt_C", "情境 C：FY2032 人力替代率", "%", None, 0.22, None, "Assumed", "無證據；C＝企業 AI 代理自行篩選、求職者 AI 代理大量自動投遞使職缺付費流量被繞過；公司法說會口頭提到求職者 AI 代理可能每人投遞 100–1,000 份（執行長口頭，無統計，Interested-party）", "", "0%")
inp("lift_A", "情境 A：FY2032 AI 配對提高每職缺營收（ARPJ）的增量", "%", None, 0.15, None, "Assumed", "公司揭露 AI 推薦的應徵占比約 70%、Career Scout 使用者季增 65%（Interested-party，無絕對數與營收歸因）；價格提升幅度無證據", "", "0%")
inp("lift_B", "情境 B：FY2032 ARPJ 增量", "%", None, 0.07, None, "Assumed", "同上", "", "0%")
inp("lift_C", "情境 C：FY2032 ARPJ 增量", "%", None, 0.0, None, "Assumed", "同上；C＝AI 配對提升被價格競爭抵銷", "", "0%")

sec("C. 營收：Staffing（原型 L）、MMT、Adjustments")
inp("stf26", "Staffing 營收年增：FY2026（日圓計）", "%", 0.03, 0.075, 0.11, "Assumed", "H1 FY2026 +10.6%（917.5 對 829.5；日本 +3.5%、歐美澳 +18%，含匯率）；基準 +7.5% 假設 H2 增速放緩（Assumed）；公司指引 1,831（H2 +4.5%）與基準相同（換算 +7.49%）", "歷史上無時數或安置人數揭露：L 原型的人數 × 利用率 × 計費工時 × 時薪未能拆解（未找到）", "0.0%")
inp("stf27", "Staffing 年增：FY2027", "%", -0.03, 0.03, 0.07, "Assumed", "無證據：貼近名目成長", "", "0.0%")
inp("stf32", "Staffing 年增：FY2032（FY2027→FY2032 線性）", "%", -0.01, 0.02, 0.04, "Assumed", "無證據：收斂", "", "0.0%")
inp("rep_stf_A", "情境 A：FY2032 Staffing 人力替代率（AI 取代的派遣／安置時數占比）", "%", None, 0.02, None, "Assumed", "無證據", "", "0%")
inp("rep_stf_B", "情境 B：FY2032 Staffing 人力替代率", "%", None, 0.06, None, "Assumed", "無證據", "", "0%")
inp("rep_stf_C", "情境 C：FY2032 Staffing 人力替代率", "%", None, 0.15, None, "Assumed", "無證據；歐美白領派遣最先受影響（推論，非揭露）", "", "0%")
inp("mmt26", "MMT 營收年增：FY2026", "%", 0.0, 0.035, 0.0714, "Assumed", "H1 FY2026 +3.6%（291.4 對 281.2；Lifestyle +9.8%、Housing −0.1%、Others −7.3%）；公司指引 6,050 億日圓（+7.14%）是 2026-08-07 所給，上半年只達 +3.6%，下半年須 +10% 以上才達標，且加總後合併營收會高出公司自己的合併指引約 1.8%，故不採為基準、只放高端", "", "0.0%")
inp("mmt27", "MMT 年增：FY2027", "%", -0.02, 0.03, 0.06, "Assumed", "無證據", "", "0.0%")
inp("mmt32", "MMT 年增：FY2032（FY2027→FY2032 線性）", "%", -0.01, 0.02, 0.04, "Assumed", "無證據：收斂", "", "0.0%")
inp("rep_mmt_A", "情境 A：FY2032 MMT 流量被 AI 代理分流占比", "%", None, 0.01, None, "Assumed", "無證據；Beauty、Dining、Travel、SUUMO 的送客流量", "", "0%")
inp("rep_mmt_B", "情境 B：FY2032 MMT 分流占比", "%", None, 0.04, None, "Assumed", "無證據", "", "0%")
inp("rep_mmt_C", "情境 C：FY2032 MMT 分流占比", "%", None, 0.10, None, "Assumed", "無證據", "", "0%")
inp("adj_rev", "Adjustments（分部間消除，營收，每年）", "十億日圓", -36.0, -29.0, -22.0, "Derived", "FY2025 −29.166、H1 FY2026 −14.455（決算說明 p.15／p.25）", "", "0.0")

sec("D. 推論成本（只讀 Tokenomics 快照；不自行估 token 價格）")
inp("js_u0", "求職者 AI 代理（Career Scout）活躍使用者 FY2026（百萬）", "百萬人", 0.5, 3.0, 15.0, "Assumed", "未找到：公司只揭露季增 +65%（Interested-party），無絕對人數；Indeed 月活年增 +18%（公司口徑）亦無絕對數", UE, "0.0")
inp("js_g", "求職者 AI 代理使用者年增（FY2027 起）", "%", 0.0, 0.40, 0.80, "Assumed", "無證據", "", "0%")
inp("js_inter", "每使用者每月互動次數", "次", 10, 30, 100, "Assumed", "無公司揭露", "", "0")
inp("em_n", "企業 AI 代理（Talent Scout）使用雇主數 FY2032（百萬）", "百萬家", 0.05, 0.3, 1.0, "Assumed", "公司揭露使用 Indeed 的雇主 3.3 百萬（FY2024 期間，Interested-party）；Talent Scout 使用企業數季增 +40%，無絕對數", UE, "0.00")
inp("em_inter", "每雇主每月 AI 呼叫次數", "次", 50, 300, 1500, "Assumed", "無公司揭露", "", "0")
inp("tok_chat", "每次互動 token 數（一般聊天基數）", "token", 1000, 2000, 4000, "Assumed", "未取得：公司未揭露 token 量或代理任務量，無法由揭露校準每任務 token；此為 Assumed，不是揭露值", "", "0")
inp("tok_mult", "任務倍數（IF_TaskTokMult 第 2 個任務類別）", "倍", 1.0, tk_taskmult[1], 9.2, "Assumed", f"Tokenomics {TKV} IF_TaskTokMult＝{[round(x,2) for x in tk_taskmult]}；對應哪個任務類別待 AI供應鏈 確認，低＝一般聊天、高＝第 3 類", "", "0.00")
inp("ptok", "向模型商購買的市場價（US$／百萬 token，參考請求混合）", "US$/M", tk_fc_luna, tk_luna, tk_sol, "Analogy", f"Tokenomics {TKV}：基準＝IF_PriceRef_Luna {tk_luna:.4f}；高＝IF_PriceRef_Sol {tk_sol:.3f}；低＝IF_FullCost_Luna（VR200 基準）{tk_fc_luna:.4f} 為模型商自己做的全成本下限，不是市場價；採用哪一級模型為 Assumed", "待 AI供應鏈 登錄軟體公司採購價名稱", "0.0000")
inp("route_cheap", "路由到便宜模型（IF_PriceRef_Luna 級）的 token 占比；只在 ptok 高於 Luna 時有效", "%", None, 0.0, 0.7, "Assumed", "模型組合假設：以任務路由降低成本；無公司揭露", "", "0%")
inp("ptok_eff", "有效 token 價格＝ptok ×（1 − 路由占比）＋ Luna 價 × 路由占比", "US$/M", None, f"=@@ptok@@*(1-@@route_cheap@@)+{tk_luna}*@@route_cheap@@", None, "Derived", f"Tokenomics {TKV} IF_PriceRef_Luna", "", "0.0000")

sec("E. 損益與現金流（分部 EBITDA+S → 營業利益）")
inp("hrt_cost_h1", "HR Technology 成本（營收 − EBITDA+S）H1 FY2026（百萬美元）", "百萬美元", None, round(HRT_COST_H1, 1), None, "Derived", E26 + " p.15：(945,521 − 449,250) 百萬日圓 ÷ 平均匯率 159.2；H1 FY2025 同法 3,038（÷145.9），H1 年增僅約 +2.6%（美元計）", "成本近乎持平而營收 +24%（美元計）：觀察到的規模經濟，G3 第 1 條容許依固定＋變動成本延伸；Sens 保留成本隨營收成長的下緣", "#,##0.0")
inp("c_h2", "H2 FY2026 成本相對 H1 的增幅（美元計）", "%", 0.0, 0.04, 0.12, "Assumed", "H1 FY2026 年增約 +2.6%（美元計）；H2 通常含招聘與行銷旺季，無證據", "", "0.0%")
inp("cg27", "HR Technology 成本年增（美元計）：FY2027", "%", 0.02, 0.05, 0.12, "Assumed", "最近兩個半年成本年增僅 +2.6%（美元計，Derived）；基準 5%＝略高於觀察、低於營收成長；高案＝接近營收成長（全期持平利益率的下緣）", "", "0.0%")
inp("cg32", "HR Technology 成本年增：FY2032（FY2027→FY2032 線性）", "%", 0.03, 0.04, 0.08, "Assumed", "無證據", "", "0.0%")
inp("m_inc", "AI 增量營收的流入 EBITDA+S 比（邊際）", "%", 0.50, 0.75, 0.90, "Assumed", "平台營收增量邊際利益高；無揭露", "", "0%")
inp("m_lost", "AI 侵蝕（HR Technology 與 MMT 損失營收）的流出 EBITDA+S 比", "%", 0.70, 0.85, 0.95, "Assumed", "損失營收的固定成本不減；無揭露", "", "0%")
inp("stf_m", "Staffing EBITDA+S 率（基準＝最近四季，全期持平）", "%", 0.04, TTM_STF_E / TTM_STF_R, 0.075, "Derived", f"最近四季（FY2025 − H1 FY2025 ＋ H1 FY2026）{TTM_STF_E:.1f}／{TTM_STF_R:.1f}；FY2023 6.0%、FY2024 5.8%、FY2025 5.9%、H1 FY2026 6.0%（歷史窄幅，無規模經濟證據）", "低／高只放 Sens", "0.00%")
inp("stf_m_lost", "AI 侵蝕（Staffing 損失營收）的流出 EBITDA+S 比", "%", 0.08, 0.15, 0.25, "Assumed", "派遣營收損失以毛利計：Staffing 分部毛利率未找到（公司只揭露分部 EBITDA+S），區間含典型人力派遣毛利水準；無揭露", "", "0%")
inp("mmt_m", "MMT EBITDA+S 率（基準＝最近四季，全期持平）", "%", 0.22, TTM_MMT_E / TTM_MMT_R, 0.32, "Derived", f"最近四季 {TTM_MMT_E:.1f}／{TTM_MMT_R:.1f}；FY2024 25.4%、FY2025 27.4%、H1 FY2025 31.9%、H1 FY2026 31.4%（季節性：上半年高）", "低／高只放 Sens", "0.00%")
inp("adj_eb", "Adjustments（EBITDA+S，分部間與公司費用，每年）", "十億日圓", -14.0, -10.0, -7.0, "Derived", "FY2025 −10.326、H1 FY2026 −5.030", "", "0.0")
inp("dax_pct", "折舊攤銷（不含使用權資產折舊）占營收", "%", 0.014, TTM_DAX / TTM_REV, 0.022, "Derived", f"最近四季 {TTM_DAX:.1f}／{TTM_REV:.1f}（分部附註口徑；FY2025 1.9%）", "EBITDA+S 加回此項與股票薪酬、其他營業費用淨額後等於營業利益", "0.00%")
inp("sbc_pct", "股票薪酬占營收（費用化；公司 FY2026 預期 US$490m 為 Interested-party，不作基準）", "%", 0.014, fv("sbc_FY2025") / fv("rev_FY2025"), 0.022, "Derived", "FY2025 63.8／3,697.4（現金流量表；FY2023 2.3%、FY2024 2.3%、FY2025 1.7%）", "DCF 標準口徑：股票薪酬費用化、不加回；加回對照見 Recon", "0.00%")
inp("noth", "其他營業費用淨額（其他營業費用 − 其他營業收益，每年）", "十億日圓", 0.0, 10.0, 30.0, "Assumed", "FY2023 40.6、FY2024 36.4、FY2025 29.9（含減損與一次性）、H1 FY2026 −0.6；最近四季約 18；基準 10", "含收購相關與減損，非經常性成分無法分離（未找到）", "0.0")
inp("cogs_pct", "營業成本占營收（不含推論成本；基準＝最近四季）", "%", 0.36, TTM_COGS / TTM_REV, 0.42, "Derived", f"最近四季 {TTM_COGS:.1f}／{TTM_REV:.1f}；FY2023 42.5%、FY2024 41.4%、FY2025 40.8%、H1 FY2026 38.1%（組合轉向 HR Technology 的結果，基準持平於最近四季）", "僅影響毛利與營業費用的劃分，不影響營業利益（營業利益由 EBITDA+S 橋接決定）", "0.0%")
inp("nonop", "營業外淨額（稅前利益 − 營業利益，每年）", "十億日圓", 5.0, 15.0, 30.0, "Assumed", "FY2023 23.7、FY2024 36.6、FY2025 14.1、H1 FY2026 14.3（金融收益減金融費用、關聯企業損益）；最近四季約 18.9；現金運用於買回，基準 15", "", "0.0")
inp("tax", "稅率", "%", 0.20, 0.23, 0.28, "Derived", "FY2023 16.8%、FY2024 22.6%、FY2025 22.9%、H1 FY2026 22.1%（IFRS 有效稅率）", "", "0%")
inp("nci_sh", "非控制權益占當期利益比例", "%", 0.0, 0.0, 0.01, "Derived", "FY2025 當期利益 496.680、歸屬母公司 496.912（非控制權益約 0）", "", "0.0%")
inp("da_pct", "折舊攤銷占營收（含使用權資產折舊，現金流量表口徑）", "%", 0.025, fv("da_FY2025") / fv("rev_FY2025"), 0.033, "Derived", "FY2025 107.1／3,697.4＝2.9%", "", "0.00%")
inp("cx_pct", "資本支出占營收（有形＋無形購入，加使用權資產取得）", "%", 0.022, 0.027, 0.033, "Assumed", f"FY2025 有形 10.7＋無形 51.6＝62.3（1.7%）；使用權資產取得金額未取得，以使用權資產折舊（FY2025 現金流量表折舊 107.1 − 分部口徑 70.0＝37.0，約 1.0%）為代理；合計 2.7%", "", "0.00%")
inp("wc_k", "營運資金增加占營收增量", "%", 0.0, 0.03, 0.10, "Assumed", "G3 第 2 條：正值＝營運資金增加（現金流出）；Recruit 歷史「營運資金增加 ÷ 營收增量」未逐年取得（H1 FY2026 營業現金流 466.5 對營業利益 513.7）", "", "0%")
inp("dps0", "每股股利 FY2026（日圓；公司預計 26.00，中期 13.00）", "日圓", None, float(fv("div_h1_26")) * 2, None, "Interested-party", E26 + "（公司指引）", "來源誘因：管理層指引；FY2025 實付 25.00")
inp("dps_g", "每股股利年增（FY2027 起）", "%", 0.0, 0.05, 0.10, "Assumed", "無政策揭露可推導", "", "0%")
inp("ttm_oi", "最近四季營業利益（FY2025 − H1 FY2025 ＋ H1 FY2026，IFRS）", "十億日圓", None, TTM_OI, None, "Derived", E25 + "、" + E26, "", "#,##0.000")
inp("ttm_rev", "最近四季營收", "十億日圓", None, TTM_REV, None, "Derived", "同上", "", "#,##0.000")
inp("ttm_ebs", "最近四季合併 EBITDA+S", "十億日圓", None, TTM_EBS, None, "Derived", "同上（公司非 IFRS 口徑）", "", "#,##0.000")
inp("h1_oi", "H1 FY2026 營業利益（2026-04～09，IFRS）", "十億日圓", None, fv("oi_H1FY2026") / 1000, None, "Verified", E26 + " p.9", "僅用於合理性診斷與 Recon，不進模型", "#,##0.000")
inp("h1_rev", "H1 FY2026 營收", "十億日圓", None, fv("rev_H1FY2026") / 1000, None, "Verified", E26 + " p.9", "同上", "#,##0.000")

sec("F. 折現率與估值規則")
inp("rf", f"無風險利率（日本 10 年期國債，{RFDATE.isoformat()}；同批統一值）", "%", None, RFC["value"], None, RFC["tag"], f"software_ai/data/market_params_{PX.DATE}.json（JP）：{RFC['source']}", RFC["note"], "0.000%")
BETA_BLUME = 0.67 * float(fv("beta_sa")) + 0.33   # 單一來源：此式為 β 的唯一計算處（In 頁 beta 列、README 引用同值）
inp("beta", "β（Blume 調整：0.67 × 原始 β ＋ 0.33；原始 β 為資料商單一來源 5 年）", "倍", 0.8, BETA_BLUME, 1.2, "Interested-party", f"原始 β {float(fv('beta_sa')):.2f}（stockanalysis.com 統計頁 2026-10-23，口徑未揭露；第二來源未取得）× 0.67 ＋ 0.33 ＝ {BETA_BLUME:.3f}；Blume 係數為 DCF 規格慣例（單一來源，記於本列與 README）", "單一來源（未取得第二來源），區間 0.8–1.2 為 Assumed；原始 β 0.99 與調整後 0.993 差異極小", "0.000")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%（敏感度 4–6%）", "", "0.0%")
inp("kd", "稅前負債成本", "%", 0.005, 0.012, 0.025, "Assumed", "有息負債僅租賃負債與微量借款（占資本約 0.7%），權重近零；未逐筆查證利率", "", "0.0%")
inp("g_tv", "永續成長率", "%", 0.01, 0.02, 0.03, "Assumed", f"標準規格預設 3%；日本名目成長與 JGB 10 年 {RFC['value'] * 100:.2f}% 下改用 2%（偏離標準，見 README）；公司約 4 成營收為美元計價", "", "0.0%")
RB_ = lambda k_: f"software_ai/data/relmult_hist/out/recruit.json groups.{GN[k_]}（base_source：{RMSEG[k_]['base_source']}；有效點 P/S {RMSEG[k_]['valid_points']['ps']}、PSG {RMSEG[k_]['valid_points']['psg']}）"
_REL_NOTE = "三分部同取 1.00（G3 第 4 條退路；README 複製規則 (4)「分部間不同質者該分部 rel_mult 取 1.00」）。JSON 為「Recruit 全公司」對各分部同業的歷史相對值：全公司含低利潤 Staffing（HR Technology 占約七成 EBITDA+S），套到高利潤的 HR Technology 等於把 Staffing 的稀釋重複扣一次，套到 Staffing 則重複計入 HR Technology 溢價；分部層級的歷史相對倍數無資料。區間 0.7–1.5 為 Assumed，Sens 另列『全公司對分部加權同業的歷史中位 %.3f 乘在加總上』與『各分部取工具輸出讀數』兩個對照案"
inp("rel_hrt", "HR Technology 相對倍數 rel_mult（取 1.00）", "倍", 0.7, 1.0, 1.5, "Assumed", f"工具輸出讀數（對照，不採用）：P/S 讀數 {RMSEG['hrt']['ps_reading']:.3f}，見 Peers 頁", _REL_NOTE % CO_MED, "0.000")
inp("rel_stf", "Staffing 相對倍數 rel_mult（取 1.00）", "倍", 0.7, 1.0, 1.5, "Assumed", f"工具輸出讀數（對照，不採用）：P/S 讀數 {RMSEG['stf']['ps_reading']:.2f}，見 Peers 頁", _REL_NOTE % CO_MED, "0.000")
inp("rel_mmt", "MMT 相對倍數 rel_mult（取 1.00）", "倍", 0.7, 1.0, 1.5, "Assumed", f"工具輸出讀數（對照，不採用）：P/S 讀數 {RMSEG['mmt']['ps_reading']:.3f}，見 Peers 頁", _REL_NOTE % CO_MED, "0.000")
_PSSRC = f"software_ai/data/relmult_hist/out/{PPF}（市值÷TTM 營收；價格日 {PS_ASOF.isoformat()}，非該日者逐家標逾期，見 Peers 頁）"
inp("psm_hrt", f"HR Technology 同業中位 P/S（{PS_ASOF.isoformat()} 現價；Comparable 主腿）", "倍", PSQ["hrt"][0], f"=Peers!$C${PSMED['hrt']}", PSQ["hrt"][2], "Analogy", _PSSRC + "；低／高＝同業第 1／第 3 四分位", f"P/S＝市值÷TTM 營收；4 家含 Info Edge（P/S {PSROWS_D['NAUKRI']:.1f}，含投資組合，拉高中位）", "0.00")
inp("psm_stf", f"Staffing 同業中位 P/S（{PS_ASOF.isoformat()} 現價）", "倍", PSQ["stf"][0], f"=Peers!$C${PSMED['stf']}", PSQ["stf"][2], "Analogy", "同上", f"{len(PSROWS_N['stf'])} 家；價格日最舊 {min(x[4] for x in PSROWS_N['stf']).isoformat()}", "0.00")
inp("psm_mmt", f"MMT 同業中位 P/S（{PS_ASOF.isoformat()} 現價）", "倍", PSQ["mmt"][0], f"=Peers!$C${PSMED['mmt']}", PSQ["mmt"][2], "Analogy", "同上", f"{len(PSROWS_N['mmt'])} 家（日本平台）；價格日最舊 {min(x[4] for x in PSROWS_N['mmt']).isoformat()}", "0.00")
inp("w_dcf", "加權目標價：DCF 權重", "%", 0.3, 0.5, 0.7, "Assumed", "預設 DCF 50%＋Comparable 50%（個股模型原則第 4 節）", "", "0%")
inp("tpw_A", "情境權重 A（樂觀）", "%", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", "0%")
inp("tpw_B", "情境權重 B（基準）", "%", None, 0.50, None, "Assumed", "同上", "", "0%")
inp("tpw_C", "情境權重 C（保守）", "%", None, 0.25, None, "Assumed", "同上", "", "0%")
inp("cons_tp", "賣方平均目標價（日圓；16 家，2026-10-23）", "日圓", None, float(fv("cons_tp")), None, PSTAT, "stockanalysis.com 統計頁（頁面日期 2026-10-23，早於現價日，逾期）", "來源誘因：賣方預估；只作對照", "#,##0")
inp("g_rev26", "公司指引：FY2026 營收（十億日圓；2026-08-07 上修，11-11 維持）", "十億日圓", None, fv("g_rev_FY2026"), None, PSTAT, E26, "來源誘因：管理層指引；只作 Recon 對照，不進模型", "#,##0.0")
inp("g_ebs26", "公司指引：FY2026 EBITDA+S（十億日圓）", "十億日圓", None, fv("g_ebs_FY2026"), None, PSTAT, E26, "同上", "#,##0.0")
inp("g_oi26", "公司指引：FY2026 營業利益（十億日圓）", "十億日圓", None, fv("g_oi_FY2026"), None, PSTAT, E26, "同上", "#,##0.0")
inp("g_eps26", "公司指引：FY2026 基本 EPS（日圓）", "日圓", None, fv("g_eps_FY2026"), None, PSTAT, E26, "同上", "#,##0.00")
inp("g_hrt26", "公司指引：FY2026 HR Technology 營收（百萬美元）", "百萬美元", None, fv("g_hrt_usd_FY2026"), None, PSTAT, "FY2026 Q2 簡報 slide 19（2026-11-11 上修）", "同上", "#,##0")
inp("g_stf26", "公司指引：FY2026 Staffing 營收（十億日圓）", "十億日圓", None, fv("g_stf_rev_FY2026"), None, PSTAT, "決算短信 FY2026 Q1（2026-08-07）", "同上", "#,##0.0")
inp("g_mmt26", "公司指引：FY2026 MMT 營收（十億日圓）", "十億日圓", None, fv("g_mmt_rev_FY2026"), None, PSTAT, "決算短信 FY2026 Q1（2026-08-07）", "同上", "#,##0.0")

NAMES_SCN = {"rep_hrt_A", "rep_hrt_B", "rep_hrt_C", "lift_A", "lift_B", "lift_C", "rep_stf_A", "rep_stf_B", "rep_stf_C", "rep_mmt_A", "rep_mmt_B", "rep_mmt_C", "tpw_A", "tpw_B", "tpw_C"}

put(IN, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁，不進目標價）。標記＝Verified／Interested-party／Analogy／Assumed／Derived。本版未做先驗。", BOLD)
put(IN, "A2", "事實來源：data/facts_recruit.csv、data/research_recruit.md；推論成本只讀 data/tokenomics_snapshot_v22.6.json（Tokenomics v22.6）。金額十億日圓（HR Technology 美元計價部分為百萬美元），EPS 與股價日圓。FY 以起始年命名，FY2026＝2026-04～2027-03。", None)
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因／說明"]):
    put(IN, f"{L(j+1)}3", h, BOLD, HDR)
r = 4
for row in IN_ROWS:
    if row[0] == "#":
        put(IN, f"A{r}", row[1], BOLD)
        r += 1
        continue
    key, label, unit, lo, base, hi, tag, src, note, *fm = row
    fmt = fm[0] if fm else None
    INR[key] = r
    put(IN, f"A{r}", key); put(IN, f"B{r}", label); put(IN, f"C{r}", unit)
    if key in OVR:
        base = OVR[key]
    for col, v in (("D", lo), ("E", base), ("F", hi)):
        if v is None: continue
        c = put(IN, f"{col}{r}", v, BLUE if col == "E" and not (isinstance(v, str) and v.startswith("=")) else None, YEL if tag == "Assumed" and col == "E" else None)
        if isinstance(v, (datetime.date,)): c.number_format = "yyyy-mm-dd"
        elif fmt: c.number_format = fmt
    if key == "tp_date":
        IN[f"E{r}"].value = f"=EDATE(E{INR['px_date']},12)"
        IN[f"E{r}"].number_format = "yyyy-mm-dd"
    put(IN, f"G{r}", tag); put(IN, f"H{r}", src); put(IN, f"I{r}", note)
    r += 1
IN_LAST = r - 1
for _rw in range(4, IN_LAST + 1):
    for _col in "DEF":
        _v = IN[f"{_col}{_rw}"].value
        if isinstance(_v, str) and "@@" in _v:
            IN[f"{_col}{_rw}"].value = re.sub(r"@@(\w+)@@", lambda m_: f"E{INR[m_.group(1)]}", _v)
r += 1
put(IN, f"A{r}", "J. 情境驅動對照（三情境並排，進加權目標價；本節只引用上方各列，修改請改上方藍字）", BOLD)
r += 1
for j, h in enumerate(["鍵", "項目", "單位", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "標記", "說明"]):
    put(IN, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
SCN_ROWS = {}
for k, lab, unit, kA, kB, kC in (("scn_rep_hrt", "FY2032 HR Technology 人力替代率（招聘量流失）", "%", "rep_hrt_A", "rep_hrt_B", "rep_hrt_C"),
                                 ("scn_lift", "FY2032 AI 配對帶動的每職缺營收（ARPJ）增量", "%", "lift_A", "lift_B", "lift_C"),
                                 ("scn_rep_stf", "FY2032 Staffing 人力替代率", "%", "rep_stf_A", "rep_stf_B", "rep_stf_C"),
                                 ("scn_rep_mmt", "FY2032 MMT 流量分流占比", "%", "rep_mmt_A", "rep_mmt_B", "rep_mmt_C"),
                                 ("scn_w", "情境權重", "%", "tpw_A", "tpw_B", "tpw_C")):
    SCN_ROWS[k] = r
    put(IN, f"A{r}", k); put(IN, f"B{r}", lab); put(IN, f"C{r}", unit)
    for col, kk in zip("DEF", (kA, kB, kC)):
        put(IN, f"{col}{r}", f"=E{INR[kk]}", None, None, "0%")
    put(IN, f"G{r}", "Derived")
    put(IN, f"H{r}", f"引用 In 頁 {kA}／{kB}／{kC}；三情境只在此四個 AI 驅動分化（見 README『情境分化依據』）")
    r += 1
IN.column_dimensions["A"].width = 14; IN.column_dimensions["B"].width = 58; IN.column_dimensions["H"].width = 60; IN.column_dimensions["I"].width = 50


def I(key):
    return f"In!$E${INR[key]}"


# =====================================================================================
# Q 頁：事實總帳（歷史數字；PL 實績欄引用）
# =====================================================================================
Q = S["Q"]
QR = {}
put(Q, "A1", "Q — 歷史事實（決算說明、決算短信；逐列來源。十億日圓＝百萬日圓 ÷ 1000；全文見 data/facts_recruit.csv）", BOLD)
put(Q, "A2", "分部口徑：2025-04-01 起 HR Solutions 由 Matching & Solutions 移入 HR Technology，Matching & Solutions 更名 Marketing Matching Technologies（MMT）。FY2024、FY2025 與 H1 取公司重編後口徑；FY2023 為舊口徑（HR Solutions 仍在 MMT 內，公司未重編），FY2023 與 FY2024 的 HR Technology、MMT 不可比，合併與 Staffing 可比。", None)
for j, h in enumerate(["鍵", "指標", "單位", "FY2023A", "FY2024A", "FY2025A", "H1 FY2025", "H1 FY2026", "標記", "來源", "來源誘因"]):
    put(Q, f"{L(j+1)}3", h, BOLD, HDR)
PERS = ["FY2023", "FY2024", "FY2025", "H1FY2025", "H1FY2026"]


def _qv(name, scale=1000.0):
    out = []
    for p in PERS:
        try:
            out.append(fv(f"{name}_{p}") / scale)
        except KeyError:
            out.append(None)
    return out


QF = [("seg_hrt", "HR Technology 營收（含分部間）", "seg_hrt_rev", "Verified", "決算說明 FY2025 Q4 p.25；H1 取 FY2026 Q2 p.15；FY2023 為舊口徑"),
      ("seg_stf", "Staffing 營收（含分部間）", "seg_stf_rev", "Verified", "同上"),
      ("seg_mmt", "MMT 營收（含分部間；FY2023＝舊 Matching & Solutions）", "seg_mmt_rev", "Verified", "同上"),
      ("seg_adj", "Adjustments（分部間消除）", "seg_adj_rev", "Verified", "同上"),
      ("rev", "合併營收", "rev", "Verified", "FY2024 決算說明 p.17、FY2025 p.17、H1 p.9"),
      ("eb_hrt", "HR Technology 分部利益（EBITDA+S）", "seg_hrt_ebs", "Verified", "同上"),
      ("eb_stf", "Staffing 分部利益（EBITDA+S）", "seg_stf_ebs", "Verified", "同上"),
      ("eb_mmt", "MMT 分部利益（EBITDA+S）", "seg_mmt_ebs", "Verified", "同上"),
      ("eb_adj", "Adjustments（EBITDA+S）", "seg_adj_ebs", "Verified", "同上"),
      ("ebs", "合併 EBITDA+S", "seg_cons_ebs", "Verified", "同上"),
      ("cogs", "營業成本", "cogs", "Verified", "損益表"), ("oi", "營業利益（IFRS）", "oi", "Verified", "損益表"),
      ("ooi", "其他營業收益", "ooi", "Verified", "損益表"), ("ooe", "其他營業費用", "ooe", "Verified", "損益表"),
      ("pbt", "稅前利益", "pbt", "Verified", "損益表"), ("ptot", "當期利益（含非控制權益）", "profit", "Verified", "損益表"),
      ("nio", "歸屬母公司淨利", "nio", "Verified", "損益表"), ("eps", "基本 EPS（日圓）", "eps", "Verified", "損益表"),
      ("da", "折舊攤銷（含使用權資產，現金流量表）", "da", "Verified", "現金流量表"), ("dax", "折舊攤銷（不含使用權資產折舊，EBITDA+S 口徑）", "dax", "Verified", "分部附註"),
      ("sbc", "股份基礎給付費用", "sbc", "Verified", "現金流量表")]
for key, lab, fk, tag, src in QF:
    scale = 1.0 if key == "eps" else 1000.0
    vals = _qv(fk, scale)
    QR[key] = r_ = 4 + len(QR)
    put(Q, f"A{r_}", key); put(Q, f"B{r_}", lab); put(Q, f"C{r_}", "日圓" if key == "eps" else "十億日圓")
    for j, v in enumerate(vals):
        if v is not None: put(Q, f"{L(4+j)}{r_}", v, BLUE)
    put(Q, f"I{r_}", tag); put(Q, f"J{r_}", src + "（逐列來源見 data/facts_recruit.csv）")
SUBQ = [("sub_us", "HR Technology：US 營收（十億日圓）", "sub_us"), ("sub_eu", "HR Technology：Europe and Others", "sub_eu"), ("sub_jp", "HR Technology：Japan", "sub_jp"),
        ("sub_sjp", "Staffing：Japan", "sub_sjp"), ("sub_seua", "Staffing：Europe, US and Australia", "sub_seua"),
        ("sub_ml", "MMT：Lifestyle", "sub_ml"), ("sub_mh", "MMT：Housing & Real Estate", "sub_mh"), ("sub_mo", "MMT：Others", "sub_mo")]
for key, lab, fk in SUBQ:
    QR[key] = r_ = 4 + len(QR)
    put(Q, f"A{r_}", key); put(Q, f"B{r_}", lab); put(Q, f"C{r_}", "十億日圓")
    put(Q, f"F{r_}", fv(f"{fk}_FY2025"), BLUE); put(Q, f"H{r_}", fv(f"{fk}_H1FY2026"), BLUE)
    put(Q, f"I{r_}", "Verified"); put(Q, f"J{r_}", "公司固定揭露，十億日圓一位小數（決算說明 p.5）")
for key, lab, fk in (("usd_us", "HR Technology US 營收（百萬美元）", "usd_us"), ("usd_eu", "HR Technology Europe and Others（百萬美元）", "usd_eu"), ("usd_jp", "HR Technology Japan（百萬美元）", "usd_jp")):
    QR[key] = r_ = 4 + len(QR)
    put(Q, f"A{r_}", key); put(Q, f"B{r_}", lab); put(Q, f"C{r_}", "百萬美元")
    put(Q, f"F{r_}", fv(f"{fk}_FY2025"), BLUE); put(Q, f"H{r_}", fv(f"{fk}_H1FY2026"), BLUE)
    put(Q, f"I{r_}", "Verified"); put(Q, f"J{r_}", "公司揭露美元計區域營收（決算說明 p.5）")
QR["fxh"] = r_ = 4 + len(QR)
put(Q, f"A{r_}", "fxh"); put(Q, f"B{r_}", "平均匯率（日圓/美元）"); put(Q, f"C{r_}", "日圓/美元")
put(Q, f"G{r_}", fv("fx_h1_25"), BLUE); put(Q, f"H{r_}", fv("fx_h1_26"), BLUE); put(Q, f"I{r_}", "Verified"); put(Q, f"J{r_}", "決算說明／決算短信")
Q.column_dimensions["B"].width = 44; Q.column_dimensions["J"].width = 80


def QQ(key, i):  # i: 0..4 -> D..H
    return f"Q!${L(4+i)}${QR[key]}"


# =====================================================================================
# PL 頁：三情境分部營收與損益；標準損益表（情境 B）
# =====================================================================================
PL = S["PL"]
put(PL, "A1", "PL — 營收分部推導與損益（十億日圓；HR Technology 區域營收為百萬美元；三情境 A／B／C；FY2023A–FY2025A 實績，FY2026E–FY2032E 預測）", BOLD)
put(PL, "A2", "命題模組：HR Technology（原型 A 變形）美國營收＝日均職缺指數 × ARPJ 指數；AI 淨效果＝ARPJ 增量（AI 配對）− 人力替代率造成的招聘量侵蝕 − 推論成本。Staffing＝原型 L（以營收成長與替代率簡化；時數、人數未揭露）。FY2023A 的 HR Technology 與 MMT 為舊口徑（見 Q 頁說明），不與 FY2024 起可比。變數名稱待 unit_economics 擴充後對齊。", None)
HR = 4
put(PL, f"A{HR}", "項目", BOLD, HDR); put(PL, f"B{HR}", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{HR}", y, BOLD, HDR)
TR, RR, SR = 5, 6, 7
put(PL, f"A{TR}", "年度序號 t（FY2025＝0）"); put(PL, f"B{TR}", "序號")
put(PL, f"A{RR}", "AI 效果爬升比例 t／7（FY2032＝1）"); put(PL, f"B{RR}", "比例")
put(PL, f"A{SR}", "線性收斂比例（FY2027＝0，FY2032＝1）"); put(PL, f"B{SR}", "比例")
for j in range(10):
    put(PL, f"{CL[j]}{TR}", j - 2)
    put(PL, f"{CL[j]}{RR}", f"=MAX(0,{CL[j]}{TR})/7", None, None, "0.000")
    put(PL, f"{CL[j]}{SR}", f"=MAX(0,{CL[j]}{TR}-2)/5", None, None, "0.000")


def path(a, b, col):
    return f"({I(a)}+({I(b)}-{I(a)})*{col}${SR})"


PR = {}
BLOCK_ROWS = ["post_i", "arpj_i", "us_b", "eu_b", "jp_b", "hrt_b", "hrt_ero", "hrt_inc", "hrt_usd", "fxr", "hrt", "stf_b", "stf_ero", "stf", "mmt_b", "mmt_ero", "mmt", "adj", "rev",
              "chk_seg", "chk_sub", "rev_noai", "ai_inc", "ai_ero", "js_u", "inf_js", "inf_em", "inf", "ai_net", "ai_oi",
              "cost_usd", "eb_hrt", "eb_stf", "eb_mmt", "eb_adj", "ebs", "ebs_m", "chk_eb", "dax", "sbc", "noth", "oi", "chk_br", "cogs", "gp", "opx", "nonop", "pbt", "tax", "ni", "nci", "nio", "eps", "om"]
LABEL = {
    "post_i": ("美國日均付費職缺數指數（FY2025＝1.00）", "指數"), "arpj_i": ("美國 ARPJ 指數（每職缺營收；FY2025＝1.00）", "指數"),
    "us_b": ("美國營收基準＝FY2025 × 職缺指數 × ARPJ 指數（無 AI 影響）", "百萬美元"), "eu_b": ("歐洲及其他營收基準", "百萬美元"), "jp_b": ("日本營收基準", "百萬美元"),
    "hrt_b": ("HR Technology 營收基準（美元，無 AI 影響）", "百萬美元"), "hrt_ero": ("AI 侵蝕：人力替代率造成的招聘量流失（美元）", "百萬美元"),
    "hrt_inc": ("AI 增量：AI 配對提高每職缺營收 ARPJ（美元）", "百萬美元"), "hrt_usd": ("HR Technology 營收（美元）", "百萬美元"),
    "fxr": ("日圓兌美元（FY2025 為隱含平均匯率）", "日圓/美元"), "hrt": ("HR Technology", "十億日圓"),
    "stf_b": ("Staffing 營收基準（無 AI 影響）", "十億日圓"), "stf_ero": ("AI 侵蝕：派遣與安置時數被取代", "十億日圓"), "stf": ("Staffing", "十億日圓"),
    "mmt_b": ("MMT 營收基準（無 AI 影響）", "十億日圓"), "mmt_ero": ("AI 侵蝕：送客流量被 AI 代理分流", "十億日圓"), "mmt": ("Marketing Matching Technologies（MMT）", "十億日圓"),
    "adj": ("Adjustments（分部間消除）", "十億日圓"), "rev": ("合併營收", "十億日圓"),
    "chk_seg": ("檢查：分部合計 − 合併營收", "十億日圓"), "chk_sub": ("檢查：FY2025 子線合計 − 分部（HR Technology、Staffing、MMT 三者絕對值最大；公司子線為十億日圓一位小數）", "十億日圓"),
    "rev_noai": ("無 AI 影響的合併營收", "十億日圓"), "ai_inc": ("AI 營收增量合計", "十億日圓"), "ai_ero": ("AI 營收侵蝕合計（負值）", "十億日圓"),
    "js_u": ("求職者 AI 代理活躍使用者", "百萬人"), "inf_js": ("推論成本：求職者 AI 代理", "十億日圓"), "inf_em": ("推論成本：企業 AI 代理（Talent Scout）", "十億日圓"),
    "inf": ("推論成本合計（向模型商購買）", "十億日圓"), "ai_net": ("AI 淨效果（營收：增量 − 侵蝕 − 推論成本）", "十億日圓"),
    "ai_oi": ("AI 淨效果（營業利益：增量×邊際 − 侵蝕×邊際 − 推論成本）", "十億日圓"),
    "cost_usd": ("HR Technology 成本（美元；營收 − EBITDA+S；FY2025 為隱含）", "百萬美元"), "eb_hrt": ("EBITDA+S：HR Technology", "十億日圓"), "eb_stf": ("EBITDA+S：Staffing", "十億日圓"),
    "eb_mmt": ("EBITDA+S：MMT", "十億日圓"), "eb_adj": ("EBITDA+S：Adjustments", "十億日圓"), "ebs": ("EBITDA+S（合併）", "十億日圓"), "ebs_m": ("調整後利益率（EBITDA+S ÷ 營收）", "%"),
    "chk_eb": ("檢查：分部 EBITDA+S 合計 − 合併 EBITDA+S", "十億日圓"), "dax": ("折舊攤銷（不含使用權資產折舊）", "十億日圓"), "sbc": ("股票薪酬（費用化）", "十億日圓"),
    "noth": ("其他營業費用淨額", "十億日圓"), "oi": ("營業利益", "十億日圓"), "chk_br": ("檢查：營業利益＋折舊攤銷＋股票薪酬＋其他營業費用淨額 − 合併 EBITDA+S", "十億日圓"),
    "cogs": ("營業成本（含推論成本）", "十億日圓"), "gp": ("毛利", "十億日圓"), "opx": ("營業費用（殘差＝毛利 − 營業利益）", "十億日圓"), "nonop": ("營業外淨額", "十億日圓"),
    "pbt": ("稅前利益", "十億日圓"), "tax": ("所得稅", "十億日圓"), "ni": ("稅後淨利（含非控制權益）", "十億日圓"), "nci": ("非控制權益", "十億日圓"),
    "nio": ("歸屬母公司淨利", "十億日圓"), "eps": ("EPS（完全稀釋，日圓）", "日圓"), "om": ("營業利益率", "%"),
}
PCT = {"ebs_m", "om"}
row = 9
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}（{'樂觀' if s=='A' else '基準' if s=='B' else '保守'}）", BOLD, HDR)
    row += 1
    rows = {}
    for k in BLOCK_ROWS:
        rows[k] = row
        put(PL, f"A{row}", LABEL[k][0]); put(PL, f"B{row}", LABEL[k][1])
        row += 1
    PR[s] = rows
    row += 1
STD0 = row
scn = lambda s, key: f"In!$E${INR[key + '_' + s]}"
for s in "ABC":
    R = PR[s]
    for j in range(10):
        c = CL[j]; p = CL[j - 1] if j > 0 else None
        f = {}
        if j < 3:
            qi = j
            f["hrt"] = f"={QQ('seg_hrt', qi)}"; f["stf"] = f"={QQ('seg_stf', qi)}"; f["mmt"] = f"={QQ('seg_mmt', qi)}"; f["adj"] = f"={QQ('seg_adj', qi)}"
            f["rev"] = f"={QQ('rev', qi)}"
            f["chk_seg"] = f"={c}{R['hrt']}+{c}{R['stf']}+{c}{R['mmt']}+{c}{R['adj']}-{c}{R['rev']}"
            f["eb_hrt"] = f"={QQ('eb_hrt', qi)}"; f["eb_stf"] = f"={QQ('eb_stf', qi)}"; f["eb_mmt"] = f"={QQ('eb_mmt', qi)}"; f["eb_adj"] = f"={QQ('eb_adj', qi)}"
            f["ebs"] = f"={QQ('ebs', qi)}"
            f["ebs_m"] = f"={c}{R['ebs']}/{c}{R['rev']}"
            f["chk_eb"] = f"={c}{R['eb_hrt']}+{c}{R['eb_stf']}+{c}{R['eb_mmt']}+{c}{R['eb_adj']}-{c}{R['ebs']}"
            if j >= 1:
                f["dax"] = f"={QQ('dax', qi)}"
                f["chk_br"] = f"={c}{R['oi']}+{c}{R['dax']}+{c}{R['sbc']}+{c}{R['noth']}-{c}{R['ebs']}"
            else:
                f["chk_br"] = 0
            f["sbc"] = f"={QQ('sbc', qi)}"; f["noth"] = f"={QQ('ooe', qi)}-{QQ('ooi', qi)}"
            f["oi"] = f"={QQ('oi', qi)}"; f["cogs"] = f"={QQ('cogs', qi)}"; f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
            f["pbt"] = f"={QQ('pbt', qi)}"; f["nonop"] = f"={c}{R['pbt']}-{c}{R['oi']}"; f["ni"] = f"={QQ('ptot', qi)}"; f["tax"] = f"={c}{R['pbt']}-{c}{R['ni']}"
            f["nio"] = f"={QQ('nio', qi)}"; f["nci"] = f"={c}{R['ni']}-{c}{R['nio']}"; f["eps"] = f"={QQ('eps', qi)}"; f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
            if j == 2:
                f["post_i"] = 1; f["arpj_i"] = 1
                f["us_b"] = f"={QQ('usd_us', 2)}"; f["eu_b"] = f"={QQ('usd_eu', 2)}"; f["jp_b"] = f"={QQ('usd_jp', 2)}"
                f["hrt_b"] = f"={c}{R['us_b']}+{c}{R['eu_b']}+{c}{R['jp_b']}"; f["hrt_usd"] = f"={c}{R['hrt_b']}"
                f["fxr"] = f"={c}{R['hrt']}*1000/{c}{R['hrt_usd']}"
                f["cost_usd"] = f"=({c}{R['hrt']}-{c}{R['eb_hrt']})*1000/{c}{R['fxr']}"
                f["chk_sub"] = (f"=MAX(ABS({QQ('sub_us', 2)}+{QQ('sub_eu', 2)}+{QQ('sub_jp', 2)}-{c}{R['hrt']}),ABS({QQ('sub_sjp', 2)}+{QQ('sub_seua', 2)}-{c}{R['stf']}),"
                                f"ABS({QQ('sub_ml', 2)}+{QQ('sub_mh', 2)}+{QQ('sub_mo', 2)}-{c}{R['mmt']}))")
            else:
                f["chk_sub"] = 0
        else:
            t = f"{c}${TR}"; rr_ = f"{c}${RR}"
            first = (j == 3)
            f["post_i"] = f"={p}{R['post_i']}*(1+{I('post26') if first else path('post27','post32',c)})"
            f["arpj_i"] = f"={p}{R['arpj_i']}*(1+{I('arpj26') if first else path('arpj27','arpj32',c) + '+' + I('arpj_shift')})"
            f["us_b"] = f"=${CL[2]}{R['us_b']}*{c}{R['post_i']}*{c}{R['arpj_i']}"
            f["eu_b"] = f"={p}{R['eu_b']}*(1+{I('eg26') if first else path('eg27','eg32',c)})"
            f["jp_b"] = f"={p}{R['jp_b']}*(1+{I('jg26') if first else path('jg27','jg32',c)})"
            f["hrt_b"] = f"={c}{R['us_b']}+{c}{R['eu_b']}+{c}{R['jp_b']}"
            f["hrt_ero"] = f"=-{c}{R['hrt_b']}*{scn(s,'rep_hrt')}*{rr_}"
            f["hrt_inc"] = f"={c}{R['hrt_b']}*(1-{scn(s,'rep_hrt')}*{rr_})*{scn(s,'lift')}*{rr_}"
            f["hrt_usd"] = f"={c}{R['hrt_b']}+{c}{R['hrt_ero']}+{c}{R['hrt_inc']}"
            f["fxr"] = f"={I('fx') if first else I('fx_fwd')}"
            f["hrt"] = f"={c}{R['hrt_usd']}*{c}{R['fxr']}/1000"
            f["stf_b"] = f"={p}{R['stf_b']}*(1+{I('stf26') if first else path('stf27','stf32',c)})" if not first else f"={p}{R['stf']}*(1+{I('stf26')})"
            f["stf_ero"] = f"=-{c}{R['stf_b']}*{scn(s,'rep_stf')}*{rr_}"
            f["stf"] = f"={c}{R['stf_b']}+{c}{R['stf_ero']}"
            f["mmt_b"] = f"={p}{R['mmt_b']}*(1+{path('mmt27','mmt32',c)})" if not first else f"={p}{R['mmt']}*(1+{I('mmt26')})"
            f["mmt_ero"] = f"=-{c}{R['mmt_b']}*{scn(s,'rep_mmt')}*{rr_}"
            f["mmt"] = f"={c}{R['mmt_b']}+{c}{R['mmt_ero']}"
            f["adj"] = f"={I('adj_rev')}"
            f["rev"] = f"={c}{R['hrt']}+{c}{R['stf']}+{c}{R['mmt']}+{c}{R['adj']}"
            f["chk_seg"] = f"={c}{R['hrt']}+{c}{R['stf']}+{c}{R['mmt']}+{c}{R['adj']}-{c}{R['rev']}"
            f["chk_sub"] = 0
            f["rev_noai"] = f"={c}{R['hrt_b']}*{c}{R['fxr']}/1000+{c}{R['stf_b']}+{c}{R['mmt_b']}+{c}{R['adj']}"
            f["ai_inc"] = f"={c}{R['hrt_inc']}*{c}{R['fxr']}/1000"
            f["ai_ero"] = f"={c}{R['hrt_ero']}*{c}{R['fxr']}/1000+{c}{R['stf_ero']}+{c}{R['mmt_ero']}"
            tokq = f"{I('tok_chat')}*{I('tok_mult')}"
            f["js_u"] = f"={I('js_u0')}*(1+{I('js_g')})^MAX(0,{t}-1)"
            f["inf_js"] = f"={c}{R['js_u']}*{I('js_inter')}*12*{tokq}*{I('ptok_eff')}*{c}{R['fxr']}/1000000000"
            f["inf_em"] = f"={I('em_n')}*{rr_}*{I('em_inter')}*12*{tokq}*{I('ptok_eff')}*{c}{R['fxr']}/1000000000"
            f["inf"] = f"={c}{R['inf_js']}+{c}{R['inf_em']}"
            f["ai_net"] = f"={c}{R['ai_inc']}+{c}{R['ai_ero']}-{c}{R['inf']}"
            f["ai_oi"] = (f"={c}{R['hrt_inc']}*{c}{R['fxr']}/1000*{I('m_inc')}+{c}{R['hrt_ero']}*{c}{R['fxr']}/1000*{I('m_lost')}"
                          f"+{c}{R['stf_ero']}*{I('stf_m_lost')}+{c}{R['mmt_ero']}*{I('m_lost')}-{c}{R['inf']}")
            f["cost_usd"] = f"={I('hrt_cost_h1')}*(2+{I('c_h2')})" if first else f"={p}{R['cost_usd']}*(1+{path('cg27','cg32',c)})"
            f["eb_hrt"] = (f"=({c}{R['hrt_b']}-{c}{R['cost_usd']})*{c}{R['fxr']}/1000+{c}{R['hrt_inc']}*{c}{R['fxr']}/1000*{I('m_inc')}"
                           f"+{c}{R['hrt_ero']}*{c}{R['fxr']}/1000*{I('m_lost')}-{c}{R['inf']}")
            f["eb_stf"] = f"={c}{R['stf_b']}*{I('stf_m')}+{c}{R['stf_ero']}*{I('stf_m_lost')}"
            f["eb_mmt"] = f"={c}{R['mmt_b']}*{I('mmt_m')}+{c}{R['mmt_ero']}*{I('m_lost')}"
            f["eb_adj"] = f"={I('adj_eb')}"
            f["ebs"] = f"={c}{R['eb_hrt']}+{c}{R['eb_stf']}+{c}{R['eb_mmt']}+{c}{R['eb_adj']}"
            f["ebs_m"] = f"={c}{R['ebs']}/{c}{R['rev']}"
            f["chk_eb"] = f"={c}{R['eb_hrt']}+{c}{R['eb_stf']}+{c}{R['eb_mmt']}+{c}{R['eb_adj']}-{c}{R['ebs']}"
            f["dax"] = f"={c}{R['rev']}*{I('dax_pct')}"; f["sbc"] = f"={c}{R['rev']}*{I('sbc_pct')}"; f["noth"] = f"={I('noth')}"
            f["oi"] = f"={c}{R['ebs']}-{c}{R['dax']}-{c}{R['sbc']}-{c}{R['noth']}"
            f["chk_br"] = f"={c}{R['oi']}+{c}{R['dax']}+{c}{R['sbc']}+{c}{R['noth']}-{c}{R['ebs']}"
            f["cogs"] = f"={I('cogs_pct')}*{c}{R['rev']}+{c}{R['inf']}"; f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
            f["nonop"] = f"={I('nonop')}"; f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"; f["tax"] = f"={c}{R['pbt']}*{I('tax')}"; f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"
            f["nci"] = f"={c}{R['ni']}*{I('nci_sh')}"; f["nio"] = f"={c}{R['ni']}-{c}{R['nci']}"; f["eps"] = f"={c}{R['nio']}*1000/({I('sh_dil')})"; f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
        for k, v in f.items():
            cell = put(PL, f"{c}{R[k]}", v)
            cell.number_format = "0.0%" if k in PCT else ("0.00" if k in ("eps", "post_i", "arpj_i") else "#,##0.0")

# 標準損益表（情境 B；IFRS）
row = STD0
put(PL, f"A{row}", "標準損益表（情境 B；IFRS 合併，十億日圓，EPS 日圓）", BOLD, HDR)
row += 1
put(PL, f"A{row}", "項目", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{row}", y, BOLD, HDR)
STDH = row
row += 1
RB = PR["B"]
IX = {}
std_def = [
    ("rev", "營收", "十億日圓", lambda c, j: f"={c}{RB['rev']}"),
    ("yoy", "營收年增率", "%", lambda c, j: (f"={c}{{rev}}/{CL[j-1]}{{rev}}-1" if j > 0 else None)),
    ("cogs", "營業成本（COGS）", "十億日圓", lambda c, j: f"={c}{RB['cogs']}"),
    ("gp", "毛利", "十億日圓", lambda c, j: f"={c}{RB['gp']}"),
    ("gm", "毛利率", "%", lambda c, j: f"={c}{{gp}}/{c}{{rev}}"),
    ("opx", "營業費用", "十億日圓", lambda c, j: f"={c}{RB['opx']}"),
    ("oi", "營業利益", "十億日圓", lambda c, j: f"={c}{RB['oi']}"),
    ("opm", "營業利益率", "%", lambda c, j: f"={c}{{oi}}/{c}{{rev}}"),
    ("oth", "其他收入（淨額）", "十億日圓", lambda c, j: f"={c}{RB['nonop']}"),
    ("pti", "稅前利益", "十億日圓", lambda c, j: f"={c}{RB['pbt']}"),
    ("tax", "所得稅", "十億日圓", lambda c, j: f"={c}{RB['tax']}"),
    ("ni", "稅後淨利（含非控制權益）", "十億日圓", lambda c, j: f"={c}{RB['ni']}"),
    ("nm", "淨利率", "%", lambda c, j: f"={c}{{ni}}/{c}{{rev}}"),
    ("eps", "EPS（完全稀釋；歸屬母公司，日圓）", "日圓", lambda c, j: f"={c}{RB['eps']}"),
]
for k, lab, unit, fn in std_def:
    IX[k] = row
    row += 1
for k, lab, unit, fn in std_def:
    rr_ = IX[k]
    put(PL, f"A{rr_}", lab); put(PL, f"B{rr_}", unit)
    for j in range(10):
        c = CL[j]
        v = fn(c, j)
        if v is None: continue
        cell = put(PL, f"{c}{rr_}", v.format(**IX))
        cell.number_format = "0.0%" if unit == "%" else ("0.00" if k == "eps" else "#,##0.0")
put(PL, f"A{row}", "比率（表尾）", BOLD)
row += 1
RID = {}
for k, lab in (("r_rev", "營收年增率"), ("r_gm", "毛利率"), ("r_opm", "營業利益率"), ("r_nm", "淨利率"), ("r_niy", "淨利年增率")):
    RID[k] = row
    put(PL, f"A{row}", lab); put(PL, f"B{row}", "%")
    for j in range(10):
        c = CL[j]
        v = {"r_rev": (f"={c}{IX['rev']}/{CL[j-1]}{IX['rev']}-1" if j else None), "r_gm": f"={c}{IX['gm']}", "r_opm": f"={c}{IX['opm']}", "r_nm": f"={c}{IX['nm']}",
             "r_niy": (f"={c}{IX['ni']}/{CL[j-1]}{IX['ni']}-1" if j else None)}[k]
        if v: put(PL, f"{c}{row}", v, None, None, "0.0%")
    row += 1
STD_NOTE = row
put(PL, f"A{row}", "標準損益表口徑：IFRS（公司法定口徑；公司另揭露非 IFRS 的 EBITDA+S，見上方情境區塊與 Recon）。預測期營業利益由「分部 EBITDA+S − 折舊攤銷（不含使用權資產折舊）− 股票薪酬 − 其他營業費用淨額」橋接得出（FY2024、FY2025 橋接與公司 EBITDA+S 一致，見檢查列）；營業成本＝營業成本率 × 營收＋推論成本，營業費用為殘差。營業利益以下取自上方情境 B 區塊。")
row += 2
PLSUM = row
put(PL, f"A{row}", "分部對帳（三情境 × 全部年度；差額單位十億日圓）", BOLD)
row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部合計 − 合併營收（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_seg']})" for c in CL) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：FY2025 子線合計 − 分部（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_sub']})" for c in CL) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：EBITDA+S 橋接差（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_br']})" for c in CL[1:]) + "," + ",".join(f"ABS({c}{PR[s]['chk_eb']})" for c in CL) + ")", None, None, "0.000")
    row += 1
PL.column_dimensions["A"].width = 62


# =====================================================================================
# DCF 頁：每情境 FCFF
# =====================================================================================
DC = S["DCF"]
put(DC, "A1", "DCF — 無槓桿自由現金流（FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；股票薪酬費用化、不加回）", BOLD)
put(DC, "A2", "金額十億日圓。期中折現；FY2026 只計評價日之後的剩餘期間（stub）。WACC 與稅率見 Val 頁。淨現金在 Val 頁以股權橋接加回；庫藏股買回視為價值中性（不入 FCFF 與股數調整，見 In 頁 bb_rem）。", None)
put(DC, "A4", "項目", BOLD, HDR); put(DC, "B4", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(DC, f"{CL[j]}4", y, BOLD, HDR)
put(DC, "A5", "期間占比（FY2026＝評價日至 3/31 的比例）")
put(DC, "A6", "折現期間（年，期中）")
put(DC, "A7", "折現因子（WACC）")
for j in range(3, 10):
    c = CL[j]
    if j == 3:
        put(DC, f"{c}5", f"=MAX(0,({I('fye')}-{I('val_date')}))/365", None, None, "0.000")
        put(DC, f"{c}6", f"={c}5/2", None, None, "0.000")
    else:
        put(DC, f"{c}5", 1, None, None, "0.000")
        put(DC, f"{c}6", f"=${CL[3]}5+{j-4}+0.5", None, None, "0.000")
    put(DC, f"{c}7", f"=1/(1+Val!$B$WACCROW)^{c}6", None, None, "0.0000")
DR = {}
row = 9
for s in "ABC":
    put(DC, f"A{row}", f"情境 {s}", BOLD, HDR)
    row += 1
    rows = {}
    for k, lab in (("oi", "營業利益（EBIT）"), ("nopat", "NOPAT＝EBIT ×（1 − 稅率）"), ("da", "＋折舊攤銷（含使用權資產折舊）"), ("cx", "− 資本支出（含使用權資產取得）"), ("wc", "− 營運資金增加"), ("fcff", "FCFF"), ("pv", "FCFF 現值（含 stub 占比）"),
                   ("int", "稅後淨利息（有息負債 × 稅前負債成本 ×（1 − 稅率））"), ("div", "股利（每股股利 × 股數）"), ("gate", "現金收支：FCFF − 稅後利息 − 股利")):
        rows[k] = row
        put(DC, f"A{row}", lab)
        row += 1
    DR[s] = rows
    R = PR[s]
    for j in range(3, 10):
        c = CL[j]; p = CL[j - 1]
        put(DC, f"{c}{rows['oi']}", f"=PL!{c}{R['oi']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['nopat']}", f"={c}{rows['oi']}*(1-{I('tax')})", None, None, "#,##0.0")
        put(DC, f"{c}{rows['da']}", f"=PL!{c}{R['rev']}*{I('da_pct')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['cx']}", f"=PL!{c}{R['rev']}*{I('cx_pct')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['wc']}", f"=(PL!{c}{R['rev']}-PL!{p}{R['rev']})*{I('wc_k')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['fcff']}", f"={c}{rows['nopat']}+{c}{rows['da']}-{c}{rows['cx']}-{c}{rows['wc']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['pv']}", f"={c}{rows['fcff']}*{c}$5*{c}$7", None, None, "#,##0.0")
        put(DC, f"{c}{rows['int']}", f"={I('debt0')}*{I('kd')}*(1-{I('tax')})", None, None, "#,##0.0")
        put(DC, f"{c}{rows['div']}", f"={I('dps0')}*(1+{I('dps_g')})^{j-3}*{I('sh_dil')}/1000", None, None, "#,##0.0")
        put(DC, f"{c}{rows['gate']}", f"={c}{rows['fcff']}-{c}{rows['int']}-{c}{rows['div']}", None, None, "#,##0.0")
    row += 1
row += 1
put(DC, f"A{row}", "股票薪酬加回對照（G5 第 3 條；只作對照，不進目標價）：EBIT 加回股票薪酬（營收 × sbc_pct）後重算 NOPAT 與 FCFF", BOLD, HDR)
row += 1
SBR = {}
for s_ in "ABC":
    SBR[s_] = {"f": row, "pv": row + 1}
    put(DC, f"A{row}", f"情境 {s_}：FCFF（股票薪酬加回）")
    put(DC, f"A{row + 1}", f"情境 {s_}：現值（含 stub 占比）")
    for j in range(3, 10):
        c = CL[j]
        put(DC, f"{c}{row}", f"={c}{DR[s_]['fcff']}+PL!{c}{PR[s_]['rev']}*{I('sbc_pct')}*(1-{I('tax')})", None, None, "#,##0.0")
        put(DC, f"{c}{row + 1}", f"={c}{row}*{c}$5*{c}$7", None, None, "#,##0.0")
    row += 2
DC.column_dimensions["A"].width = 58

# =====================================================================================
# Val 頁
# =====================================================================================
V = S["Val"]
VR = {}
put(V, "A1", "Val — 目標價（股價基準日＋12 個月）＝DCF（情境加權）× 權重 ＋ Comparable（分部 P/S 加總，情境加權）× 權重", BOLD)
put(V, "A2", "DCF 為標準 FCFF 版（個股DCF標準規格 v1.0）；Comparable 主腿為同業中位 P/S × rel_mult × 目標時點 TTM 分部營收 ÷ 基本流通股數（P/S 為母公司股東市值口徑，已含淨現金，不扣非控制權益）。五級評等：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空；先看收支關卡。", None)
r = 4
put(V, f"A{r}", "0.3 結論", BOLD)
r += 1
for j, h in enumerate(["項目", "數值", "對照", "對照", "說明"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k in ("tpdcf", "tpcomp", "tp", "px", "cons", "up", "upc", "tier", "valrate", "gate_chk", "gate_in", "rec"):
    VR[k] = r; r += 1
r += 1
put(V, f"A{r}", "0.2 折現率", BOLD); r += 1
for k, lab in (("rf", "無風險利率（基準日與現價基準日差距見下列逾期核對）"), ("beta", "β"), ("erp", "股權風險溢酬"), ("ke", "股權成本 ke"), ("kd", "稅前負債成本"), ("kdat", "稅後負債成本"),
               ("emkt", "股權市值（十億日圓）"), ("dmkt", "有息負債（十億日圓）"), ("we", "股權權重"), ("wacc", "WACC"), ("ronic", "RONIC（＝WACC，新投資價值中性）"), ("g", "永續成長率")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.1 DCF 彙總（三情境）", BOLD); r += 1
VR["dh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("pvx", "明確期 FCFF 現值（含 stub）"), ("nop33", "FY2033 NOPAT＝FY2032 NOPAT ×（1 + g）"), ("tv", "永續價值＝NOPAT(FY2033)×(1 − g／RONIC)／(WACC − g)"),
               ("pvtv", "永續價值現值"), ("ev", "企業價值 EV"), ("tvsh", "永續價值占 EV"), ("nd", "− 淨有息負債（負值＝淨現金，加回；已加下列現金流）"), ("cashr", "其中：2026-10-01 至評價日的自由現金流（FY2026E 情境 B FCFF＋稅後營業外，按天數比例 − 期中股利）"), ("nci", "− 非控制權益（只在 DCF 腿扣；帳面 × 估值倍數）"),
               ("eqv", "股權價值"), ("shv", "每股價值（日圓，評價日）"), ("dcf12", "DCF 情境價值推到 12 個月後（× (1+ke) − 股利）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.1a 終值折現年數核對（G14 第 3 條：永續價值視為最後一個預測年度年底的價值）", BOLD); r += 1
for k, lab in (("tvyr_m", "終值折現年數（模型）＝FY2032 期中折現年數 ＋ 0.5"), ("tvyr_c", "評價日到 FY2032 年度年底（EDATE(FY2026 年底, 72)）的年數（日曆日 ÷ 365）"),
               ("tvyr_d", "差（年）：模型 − 日曆（只因 2028、2032 兩個閏日；模型用 stub 加整年的 365 日慣例，與 tools/fcff_dcf.py 同；未修改）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.0 Comparable 主腿（G6）：分部 P/S 加總＝Σ（同業中位 P/S × rel_mult × 目標時點 TTM 分部營收）÷ 基本流通股數（P/S 為母公司股東市值口徑，不再扣淨債務與非控制權益）", BOLD); r += 1
VR["pm_h"] = r
for j_, h_ in enumerate(["分部", "情境 A", "情境 B", "情境 C", "同業中位 P/S × rel_mult", "rel_mult"]):
    put(V, f"{L(j_+1)}{r}", h_, BOLD, HDR)
r += 1
for k_, lab_ in (("pm_hrt", "HR Technology（目標時點 TTM 營收，十億日圓）"), ("pm_stf", "Staffing（TTM 營收）"), ("pm_mmt", "MMT（TTM 營收）"), ("pm_ev", "分部 P/S 加總（股權口徑市值）"),
                 ("pm_nd", "淨有息負債（P/S 為市值口徑，已含負債與現金，不再調整）"), ("pm_nci", "非控制權益（市值型 P/S 已是母公司股東價值，不扣）"), ("pm_eq", "股權價值"), ("pm_ps", "每股價值（日圓，目標時點；Comparable 主腿）")):
    VR[k_] = r; put(V, f"A{r}", lab_); r += 1
r += 1
put(V, f"A{r}", "情境目標價", BOLD); r += 1
for k, lab in (("t_A", "情境 A 目標價"), ("t_B", "情境 B 目標價"), ("t_C", "情境 C 目標價"), ("wsum", "情境權重合計"), ("per", "加權目標價隱含 FY2027E 本益比（歸屬母公司 EPS；分母＝情境 B 模型）"),
               ("fcf_gate", "收支關卡（基準情境 B：FY2026–FY2030 FCFF − 稅後利息 − 股利 合計，十億日圓）"), ("gate_A", "情境 A 現金收支合計（FY2026–FY2030，十億日圓）"), ("gate_C", "情境 C 現金收支合計（FY2026–FY2030，十億日圓）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["ai_B"] = r
put(V, f"A{r}", "AI 淨效果（營業利益）FY2032E：A／B／C（十億日圓）")
r += 1
VR["ai_tp"] = r
r += 2
put(V, f"A{r}", "0.4 DCF 與 Comparable 落差分解（情境 B，每股日圓；兩法皆在目標時點）", BOLD); r += 1
for k, lab in (("g_tot", "落差＝Comparable 每股 − DCF 每股"), ("g_mult", "其中：倍數（P/S 主腿加總 ÷ 基本股數 − DCF 隱含目標時點 EV ÷ 稀釋股數）"),
               ("g_lev", "其中：槓桿（P/S 主腿為股權口徑不加淨現金，DCF 由 EV 加回淨現金；兩法扣除差）"), ("g_time", "其中：時點（兩法同在目標時點）"),
               ("g_sbc", "其中：股票薪酬（DCF 已費用化、P/S 倍數不調整，本項無落差；加回對照見 0.8）"), ("g_chk", "檢查：分解合計 − 落差（應為零）"),
               ("g_evd", "DCF 隱含目標時點 EV（十億日圓）"), ("g_imp", "DCF 隱含股權價值／目標時點 TTM 分部營收合計（P/S，倍）"), ("g_sum", "P/S 主腿使用的加權 P/S（倍，含 rel_mult）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.5 本公司現行倍數與同業（第 47 條）", BOLD); r += 1
for k, lab in (("c_ev", "本公司現行 EV（現價 × 稀釋股數 ＋ 淨債務（負值＝淨現金）＋ 非控制權益帳面 × 估值倍數（現行 EV 口徑），十億日圓）"), ("c_eb", "本公司最近四季合併 EBITDA+S（公司口徑，十億日圓）"),
               ("c_mult", "本公司現行 EV／最近四季 EBITDA+S（倍；對照，無同業 EBITDA 倍數）"), ("c_ps", "本公司現行 P/S（現價 × 基本流通股數 ÷ 最近四季營收）"),
               ("c_psp", "同業原始中位 P/S 依分部目標時點營收加權（倍，未乘 rel_mult）"), ("c_ratio", "本公司現行 P/S ÷ 同業原始加權中位 P/S"),
               ("c_rel", "rel_mult 依分部營收加權（三分部皆取 1.00，Assumed）"), ("c_rr", "隱含重估（主腿採用 P/S ÷ 現行 P/S − 1）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.7 合理性關卡（G3 第 3 條；任一觸發須先診斷再發布）", BOLD); r += 1
for k, lab in (("z_dcf", "DCF 目標價 ÷ 現價（< 0.25 或 > 4 觸發）"), ("z_ev", "三情境 EV 最小值（< 0 觸發，十億日圓）"), ("z_rec", "投資建議為強力放空或強力買進（觸發）"),
               ("z_rev", "FY2026E 模型營收 ÷ 公司指引 − 1（絕對值 > 10% 觸發）"), ("z_ebt", "FY2026E 模型 EBITDA+S ÷ 公司 EBITDA+S 指引 − 1（絕對值 > 10% 觸發；同口徑）"),
               ("z_oi", "FY2026E 模型營業利益 ÷ 公司營業利益指引 − 1（絕對值 > 10% 觸發）"), ("z_any", "是否有任一觸發")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.8 DCF（股票薪酬加回）對照讀數（G5 第 3 條；只作對照，不進加權目標價）", BOLD); r += 1
for k, lab in (("sb_pvx", "明確期 FCFF 現值（SBC 加回）"), ("sb_ev", "企業價值 EV（SBC 加回）"), ("sb_shv", "每股價值（日圓，評價日；SBC 加回）"), ("sb_d12", "推到 12 個月後（× (1+ke) − 股利）"),
               ("sb_tpd", "DCF 目標價（SBC 加回；三情境加權）"), ("sb_tp", "加權目標價（若用 SBC 加回的 DCF；對照）"), ("sb_dif", "SBC 加回 DCF 目標價 − 標準 DCF 目標價（日圓）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.6 逾期核對（第 15 條；與現價基準日相差超過 2 個交易日標逾期）", BOLD); r += 1
for k, lab in (("o_rf", "無風險利率基準日"), ("o_peer", "同業 P/S 價格日"), ("o_cons", "共識目標價基準日")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1

put(V, f"B{VR['rf']}", f"={I('rf')}", None, None, "0.000%")
put(V, f"B{VR['beta']}", f"={I('beta')}", None, None, "0.000")
put(V, f"B{VR['erp']}", f"={I('erp')}", None, None, "0.0%")
put(V, f"B{VR['ke']}", f"=B{VR['rf']}+B{VR['beta']}*B{VR['erp']}", None, None, "0.00%")
put(V, f"B{VR['kd']}", f"={I('kd')}", None, None, "0.00%")
put(V, f"B{VR['kdat']}", f"=B{VR['kd']}*(1-{I('tax')})", None, None, "0.00%")
put(V, f"B{VR['emkt']}", f"={I('px')}*{I('sh_dil')}/1000", None, None, "#,##0")
put(V, f"B{VR['dmkt']}", f"={I('debt0')}", None, None, "#,##0")
put(V, f"B{VR['we']}", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})", None, None, "0.0%")
put(V, f"B{VR['wacc']}", f"=B{VR['we']}*B{VR['ke']}+(1-B{VR['we']})*B{VR['kdat']}", None, None, "0.00%")
put(V, f"B{VR['ronic']}", f"=B{VR['wacc']}", None, None, "0.00%")
put(V, f"B{VR['tvyr_m']}", f"=DCF!{CL[9]}6+0.5", None, None, "0.0000")
put(V, f"B{VR['tvyr_c']}", f"=(EDATE({I('fye')},72)-{I('val_date')})/365", None, None, "0.0000")
put(V, f"B{VR['tvyr_d']}", f"=B{VR['tvyr_m']}-B{VR['tvyr_c']}", None, None, "0.0000")
put(V, f"B{VR['g']}", f"={I('g_tv')}", None, None, "0.0%")
for j in range(3, 10):
    DC[f"{CL[j]}7"].value = DC[f"{CL[j]}7"].value.replace("WACCROW", str(VR["wacc"]))
SC = {"A": "B", "B": "C", "C": "D"}
PMK = (("pm_hrt", "hrt"), ("pm_stf", "stf"), ("pm_mmt", "mmt"))
for s in "ABC":
    c = SC[s]; D_ = DR[s]; R = PR[s]
    put(V, f"{c}{VR['pvx']}", f"=SUM(DCF!{CL[3]}{D_['pv']}:{CL[9]}{D_['pv']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['nop33']}", f"=DCF!{CL[9]}{D_['nopat']}*(1+$B${VR['g']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['tv']}", f"={c}{VR['nop33']}*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['pvtv']}", f"={c}{VR['tv']}*DCF!{CL[9]}7*(1+$B${VR['wacc']})^(-0.5)", None, None, "#,##0.0")
    put(V, f"{c}{VR['ev']}", f"={c}{VR['pvx']}+{c}{VR['pvtv']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['tvsh']}", f"={c}{VR['pvtv']}/{c}{VR['ev']}", None, None, "0.0%")
    put(V, f"{c}{VR['cashr']}", f"=(DCF!{CL[3]}{DR['B']['fcff']}+{I('nonop')}*(1-{I('tax')}))*({I('val_date')}-DATE(2026,9,30))/365-{I('dps0')}/2*{I('sh_basic')}/1000", None, None, "#,##0.0")
    put(V, f"{c}{VR['nd']}", f"=-{I('nd0')}+{c}{VR['cashr']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['nci']}", f"=-{I('nci0')}*{I('nci_mult')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['eqv']}", f"={c}{VR['ev']}+{c}{VR['nd']}+{c}{VR['nci']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['shv']}", f"={c}{VR['eqv']}*1000/({I('sh_dil')})", None, None, "#,##0.00")
    put(V, f"{c}{VR['dcf12']}", f"={c}{VR['shv']}*(1+$B${VR['ke']})^(({I('tp_date')}-{I('val_date')})/365)-{I('dps0')}*(({I('tp_date')}-{I('val_date')})/365)", None, None, "#,##0.00")
    for k_, seg_ in PMK:
        put(V, f"{c}{VR[k_]}", f"=PL!{CL[4]}{R[seg_]}*(1-({I('tp_date')}-{I('fye')})/365)+PL!{CL[5]}{R[seg_]}*({I('tp_date')}-{I('fye')})/365", None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_ev']}", "=" + "+".join(f"{c}{VR[k_]}*$E${VR[k_]}" for k_, _ in PMK), None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_nd']}", 0, None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_nci']}", 0, None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_eq']}", f"={c}{VR['pm_ev']}+{c}{VR['pm_nd']}+{c}{VR['pm_nci']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_ps']}", f"={c}{VR['pm_eq']}*1000/{I('sh_basic')}", None, None, "#,##0.00")
    put(V, f"B{VR['t_' + s]}", f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['pm_ps']}", None, None, "#,##0.00")
    put(V, f"B{VR['gate_' + s] if s != 'B' else VR['fcf_gate']}", f"=SUM(DCF!{CL[3]}{D_['gate']}:{CL[7]}{D_['gate']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_B']}", f"=PL!{CL[9]}{R['ai_oi']}", None, None, "#,##0.0")
for k_, ik_, rk_ in (("pm_hrt", "psm_hrt", "rel_hrt"), ("pm_stf", "psm_stf", "rel_stf"), ("pm_mmt", "psm_mmt", "rel_mmt")):
    put(V, f"E{VR[k_]}", f"={I(ik_)}*{I(rk_)}", None, None, "0.00")
    put(V, f"F{VR[k_]}", f"={I(rk_)}", None, None, "0.000")
put(V, f"B{VR['wsum']}", f"={I('tpw_A')}+{I('tpw_B')}+{I('tpw_C')}", None, None, "0%")
put(V, f"B{VR['per']}", f"=B{VR['tp']}/PL!{CL[4]}{PR['B']['eps']}", None, None, "0.0")
put(V, f"B{VR['tpdcf']}", f"={I('tpw_A')}*B{VR['dcf12']}+{I('tpw_B')}*C{VR['dcf12']}+{I('tpw_C')}*D{VR['dcf12']}", None, None, "#,##0.00")
put(V, f"B{VR['tpcomp']}", f"={I('tpw_A')}*B{VR['pm_ps']}+{I('tpw_B')}*C{VR['pm_ps']}+{I('tpw_C')}*D{VR['pm_ps']}", None, None, "#,##0.00")
put(V, f"B{VR['tp']}", f"={I('w_dcf')}*B{VR['tpdcf']}+(1-{I('w_dcf')})*B{VR['tpcomp']}", None, None, "#,##0.00")
put(V, f"B{VR['px']}", f"={I('px')}", None, None, "#,##0.00")
put(V, f"B{VR['cons']}", f"={I('cons_tp')}", None, None, "#,##0")
put(V, f"B{VR['up']}", f"=B{VR['tp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['upc']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['tier']}", f'=IF(B{VR["up"]}>0.5,"> +50%",IF(B{VR["up"]}>0.25,"+25% 至 +50%",IF(B{VR["up"]}>=-0.25,"−25% 至 +25%",IF(B{VR["up"]}>=-0.5,"−50% 至 −25%","< −50%"))))')
put(V, f"B{VR['valrate']}", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))')
put(V, f"B{VR['gate_in']}", f"=B{VR['fcf_gate']}", None, None, "#,##0.0")
put(V, f"B{VR['gate_chk']}", f'=IF(B{VR["fcf_gate"]}>=0,"通過（FY2026–FY2030 自由現金流扣利息與股利合計為正）","不通過（資金缺口，不得買進）")')
put(V, f"B{VR['rec']}", f'=IF(AND(B{VR["gate_in"]}<0,OR(B{VR["valrate"]}="強力買進",B{VR["valrate"]}="買進")),"收支不足",B{VR["valrate"]})')
sh = I('sh_dil')
put(V, f"B{VR['g_tot']}", f"=C{VR['pm_ps']}-C{VR['dcf12']}", None, None, "#,##0.00")
put(V, f"B{VR['g_evd']}", f"=C{VR['dcf12']}*{sh}/1000-C{VR['nd']}-C{VR['nci']}", None, None, "#,##0")
put(V, f"B{VR['g_mult']}", f"=C{VR['pm_ev']}*1000/{I('sh_basic')}-B{VR['g_evd']}*1000/{sh}", None, None, "#,##0.00")
put(V, f"B{VR['g_lev']}", f"=(C{VR['pm_nd']}+C{VR['pm_nci']})*1000/{I('sh_basic')}-(C{VR['nd']}+C{VR['nci']})*1000/{sh}", None, None, "#,##0.00")
put(V, f"B{VR['g_time']}", 0, None, None, "#,##0.00")
put(V, f"B{VR['g_sbc']}", 0, None, None, "#,##0.00")
put(V, f"B{VR['g_chk']}", f"=B{VR['g_mult']}+B{VR['g_lev']}+B{VR['g_time']}+B{VR['g_sbc']}-B{VR['g_tot']}", None, None, "#,##0.000")
SUMPM = "+".join(f"C{VR[k_]}" for k_, _ in PMK)
put(V, f"B{VR['g_imp']}", f"=(B{VR['g_evd']}+C{VR['nd']}+C{VR['nci']})/({SUMPM})", None, None, "0.00")
put(V, f"B{VR['g_sum']}", f"=C{VR['pm_ev']}/({SUMPM})", None, None, "0.00")
put(V, f"B{VR['c_ev']}", f"={I('px')}*{sh}/1000+{I('nd0')}+{I('nci0')}*{I('nci_mult')}", None, None, "#,##0")
put(V, f"B{VR['c_eb']}", f"={I('ttm_ebs')}", None, None, "#,##0.0")
put(V, f"B{VR['c_mult']}", f"=B{VR['c_ev']}/B{VR['c_eb']}", None, None, "0.0")
put(V, f"B{VR['c_ps']}", f"={I('px')}*{I('sh_basic')}/1000/{I('ttm_rev')}", None, None, "0.00")
put(V, f"B{VR['c_psp']}", "=(" + "+".join(f"C{VR[k_]}*{I(ik_)}" for (k_, _), ik_ in zip(PMK, ("psm_hrt", "psm_stf", "psm_mmt"))) + f")/({SUMPM})", None, None, "0.00")
put(V, f"B{VR['c_ratio']}", f"=B{VR['c_ps']}/B{VR['c_psp']}", None, None, "0.00")
put(V, f"B{VR['c_rel']}", "=(" + "+".join(f"C{VR[k_]}*{I(rk_)}" for (k_, _), rk_ in zip(PMK, ("rel_hrt", "rel_stf", "rel_mmt"))) + f")/({SUMPM})", None, None, "0.000")
put(V, f"B{VR['c_rr']}", f"=B{VR['g_sum']}/B{VR['c_ps']}-1", None, None, "0.0%")
for k, dref in (("o_rf", I('rf_date')), ("o_cons", I('cons_date'))):
    put(V, f"B{VR[k]}", f"={dref}", None, None, "yyyy-mm-dd")
    put(V, f"C{VR[k]}", f'=IF(NETWORKDAYS(B{VR[k]},{I("px_date")})-1>2,"逾期","正常")')
put(V, f"B{VR['o_peer']}", f"=MIN(Peers!$D${PS0}:$D${PS0 + len(PSROWS) - 1})", None, None, "yyyy-mm-dd")
put(V, f"C{VR['o_peer']}", f'=COUNTIF(Peers!$E${PS0}:$E${PS0 + len(PSROWS) - 1},"逾期")&" 列逾期（共 {len(PSROWS)} 列）；最舊價格日見 B"')
for k, lab, note in (("tpdcf", "DCF 目標價（情境加權）", "三情境 DCF 推到 12 個月後（扣期間股利）依權重 25／50／25 加權"),
                     ("tpcomp", "Comparable 目標價（P/S 主腿，情境加權）", f"同業中位 P/S（{PS_ASOF.isoformat()}，Analogy）× rel_mult（三分部皆取 1.00，Assumed）× 目標時點 TTM 分部營收 ÷ 基本流通股數"),
                     ("tp", "目標價（DCF 與 Comparable 加權）", "DCF 與 Comparable 依 In 頁權重加權"),
                     ("px", f"現價（{PXDATE.isoformat()} 收盤）", f"software_ai/data/px/{PXF}（單一來源，同批統一現價檔）"),
                     ("cons", "市場共識目標價", "stockanalysis.com 16 家，2026-10-23（早於現價日，逾期）；只作對照"),
                     ("up", "上檔空間：加權目標價", ""), ("upc", "上檔空間：Comparable 目標價", ""),
                     ("tier", "上檔空間級距", "五級固定規則；> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空"),
                     ("valrate", "估值評等（依加權目標價上檔空間，不含收支關卡）", "五級之一"),
                     ("gate_in", "入不敷出判定用：基準情境 B 收支關卡合計（十億日圓）", "供 check_rating_gate 核對；負值時買進以上改判收支不足"),
                     ("gate_chk", "收支關卡判定", "先看收支再看估值（個股模型原則第 10 節第 63 條）"), ("rec", "投資建議", "估值評等；收支關卡不通過且評等為買進以上時改為收支不足")):
    put(V, f"A{VR[k]}", lab); put(V, f"E{VR[k]}", note)
put(V, f"A{VR['ai_tp']}", "AI 淨效果 FY2032E 營業利益：情境 A − 情境 C（十億日圓）")
put(V, f"B{VR['ai_tp']}", f"=B{VR['ai_B']}-D{VR['ai_B']}", None, None, "#,##0.0")
V.column_dimensions["A"].width = 64; V.column_dimensions["E"].width = 70


# =====================================================================================
# Peers 頁：歷史相對倍數與同業 P/S
# =====================================================================================
PE = S["Peers"]
put(PE, "A1", "Peers — 歷史相對倍數（relmult_hist JSON 讀數）與同業現價 P/S（Comparable 主腿；標記 Analogy）", BOLD)
put(PE, "A2", f"同業 P/S＝市值÷TTM 營收（價格日 {PS_ASOF.isoformat()}；股數與 TTM 營收見 software_ai/data/px/peer_fundamentals_{PX.DATE}.csv；來源 software_ai/data/relmult_hist/out/{PPF}），非該日者逐家標逾期（逾期＝與現價基準日相差超過 2 個交易日）。同業會計準則與租賃處理多數頁面未載，未調整。EV／EBITDA 同業倍數未取（未做對照列）。", None)
put(PE, "A4", "歷史相對倍數 rel_mult（G5 第 1 條）：讀 software_ai/data/relmult_hist/out/recruit.json 的分組讀數（P/S 與 PSG 兩條序列；標 Derived）。JSON 的本公司序列為 Recruit 全公司，同業分組＝該分部的同業；因此各分部讀數只作對照，模型三分部 rel_mult 皆取 1.00（Assumed，見 In 頁）。", BOLD)
RMH = ["分部", "P/S 讀數", "PSG 讀數", "幾何平均（基準）", "PSG／P/S 差異", "差異大於 30%", "成長比（本公司 ÷ 同業 TTM 營收成長）", "本公司 TTM 營收成長", "同業 TTM 營收成長中位", "只用 P/S", "只用 PSG", "sens.low", "sens.high", "有效點 P/S", "有效點 PSG", "基準來源", "本模型採用 rel_mult"]
for j, h in enumerate(RMH):
    put(PE, f"{L(j+1)}5", h, BOLD, HDR)
RMROW = {"hrt": 6, "stf": 7, "mmt": 8}
for k_ in SEGS:
    rr_ = RMROW[k_]; d_ = RMSEG[k_]
    na = "不可算（PSG 有效點不足 12）"
    vals_ = [GN[k_], d_["ps_reading"], d_["psg_reading"] if d_["psg_reading"] is not None else na, d_["geo_base"], d_["divergence"] if d_["divergence"] is not None else "不可算", "不可算" if d_["divergence"] is None else ("是" if d_["divergence_gt_30pct"] else "否"),
             d_["growth_ratio"]["value"], d_["growth_ratio"]["company_g"], d_["growth_ratio"]["peer_median_g"], d_["sens"]["ps_only"], d_["sens"]["psg_only"] if d_["sens"]["psg_only"] is not None else na,
             d_["sens"]["low"], d_["sens"]["high"], d_["valid_points"]["ps"], d_["valid_points"]["psg"], d_["base_source"], f"={I('rel_' + k_)}"]
    fm_ = [None, "0.000", "0.000", "0.000", "0.0%", None, "0.000", "0.0%", "0.0%", "0.000", "0.000", "0.000", "0.000", "0", "0", None, "0.000"]
    for j, (v_, f_) in enumerate(zip(vals_, fm_)):
        put(PE, f"{L(j+1)}{rr_}", v_, BLUE if 0 < j < 15 and not isinstance(v_, str) else None, None, f_)
put(PE, "A9", f"讀數說明：PSG 有效點不足 12 季（SEEK 半年報、各同業 TTM 成長低於 2% 者記 N/M），三組 base 只含 P/S 讀數，psg_only 不可算。三分部的 JSON 讀數（HR Technology {RMSEG['hrt']['geo_base']:.2f}、Staffing {RMSEG['stf']['geo_base']:.2f}、MMT {RMSEG['mmt']['geo_base']:.2f}）皆為「Recruit 全公司」序列對各分部同業的相對值，分部間不同質，全部不採用，模型三分部 rel_mult 取 1.00（In 頁）；Sens 以「各分部取工具輸出讀數」「全公司對分部加權同業的歷史中位 {CO_MED:.3f} 乘在加總上」兩案對照。", None)
put(PE, "A11", f"Comparable 主腿：同業 P/S（G7：{PPF}，市值 ÷ 最新 TTM 營收，價格日 {PS_ASOF.isoformat()}；標 Analogy）", BOLD)
for j, h in enumerate(["公司", "分部", "P/S", "價格日", "逾期", "幣別", "代號"]):
    put(PE, f"{L(j+1)}13", h, BOLD, HDR)
for i_, (k_, tk_, nm_, ps_, dt_, cu_) in enumerate(PSROWS):
    rr_ = PS0 + i_
    put(PE, f"A{rr_}", nm_); put(PE, f"B{rr_}", GN[k_]); put(PE, f"C{rr_}", ps_, BLUE, None, "0.00"); put(PE, f"D{rr_}", dt_, None, None, "yyyy-mm-dd")
    put(PE, f"E{rr_}", f'=IF(NETWORKDAYS(D{rr_},{I("px_date")})-1>2,"逾期","正常")'); put(PE, f"F{rr_}", cu_); put(PE, f"G{rr_}", tk_)
put(PE, "A28", "同業中位 P/S", BOLD)
_a = PS0
for k_, nm_ in (("hrt", "HR Technology"), ("stf", "Staffing"), ("mmt", "MMT")):
    n_ = len(PSNAMES[k_]); rr_ = PSMED[k_]
    put(PE, f"A{rr_}", f"{nm_} 中位 P/S"); put(PE, f"C{rr_}", f"=MEDIAN(C{_a}:C{_a + n_ - 1})", None, None, "0.00")
    _a += n_
_hr_ex = sorted(x[3] for x in PSROWS if x[0] == "hrt" and x[1] != "NAUKRI")
put(PE, "A33", f"本公司現行 P/S（同表算法）：現價 × 流通股數 ÷ 最近四季營收，見 Val 頁 0.5；同業 4 家 HR 科技中 Info Edge（含大量投資組合價值）P/S {PSROWS_D['NAUKRI']:.1f} 拉高中位，去掉後中位 {_hr_ex[len(_hr_ex) // 2]:.2f}。", None)
PE.column_dimensions["A"].width = 24; PE.column_dimensions["D"].width = 18; PE.column_dimensions["P"].width = 40

# =====================================================================================
# RevDCF：現價隱含（封閉解：FY2028–FY2032 統一營業利益率 m*；情境 B 路徑）
# =====================================================================================
RV = S["RevDCF"]
put(RV, "A1", "RevDCF — 現價隱含什麼（情境 B 營收路徑；以封閉解反解 FY2028–FY2032 統一營業利益率，其餘輸入不變）", BOLD)
put(RV, "A2", "FCFF 對 FY2028–FY2032 營業利益率為線性，故以 m＝0 與 m＝1 兩個端點求 EV，線性內插到現價所需 EV。永續價值亦隨 FY2032 營業利益率線性變動。", None)
RVR = {}
r = 4
for k, lab in (("px", "現價（日圓）"), ("eqt", "現價隱含股權價值（十億日圓）"), ("evr", "現價隱含企業價值 EV（十億日圓；加回淨債務、扣淨現金）"),
               ("ev0", "EV(m＝0)"), ("ev1", "EV(m＝1)"), ("m1", "現價隱含 FY2028–FY2032 營業利益率"), ("m0", "模型情境 B FY2028–FY2032 平均營業利益率"),
               ("sps", "P/S 主腿：現價 ÷ 模型每股價值（現價／Comparable）"), ("smul", "P/S 主腿：現價隱含股權價值／目標時點 TTM 分部營收合計（倍）"), ("smod", "P/S 主腿：模型加總／同一營收（倍，含 rel_mult）"),
               ("rv0", "模型情境 B FY2028 營收（十億日圓）"), ("w0", "模型 WACC")):
    RVR[k] = r; put(RV, f"A{r}", lab); r += 1
RB = PR["B"]; DB = DR["B"]
yrs_c = [CL[5], CL[6], CL[7], CL[8], CL[9]]
put(RV, f"B{RVR['px']}", f"={I('px')}", None, None, "#,##0.00")
put(RV, f"B{RVR['eqt']}", f"=B{RVR['px']}*{I('sh_dil')}/1000", None, None, "#,##0")
put(RV, f"B{RVR['evr']}", f"=B{RVR['eqt']}-Val!C{VR['nd']}+{I('nci0')}*{I('nci_mult')}", None, None, "#,##0")


def ev_expr(m):
    parts = [f"SUM(DCF!{CL[3]}{DB['pv']}:{CL[4]}{DB['pv']})"]
    for c in yrs_c:
        parts.append(f"(({m})*PL!{c}{RB['rev']}*(1-{I('tax')})+PL!{c}{RB['rev']}*({I('da_pct')}-{I('cx_pct')})-DCF!{c}{DB['wc']})*DCF!{c}$7")
    tv = f"({m})*PL!{CL[9]}{RB['rev']}*(1-{I('tax')})*(1+Val!$B${VR['g']})*(1-Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{CL[9]}$7*(1+Val!$B${VR['wacc']})^(-0.5)"
    parts.append(tv)
    return "+".join(parts)


put(RV, f"B{RVR['ev0']}", "=" + ev_expr("0"), None, None, "#,##0")
put(RV, f"B{RVR['ev1']}", "=" + ev_expr("1"), None, None, "#,##0")
put(RV, f"B{RVR['m1']}", f"=(B{RVR['evr']}-B{RVR['ev0']})/(B{RVR['ev1']}-B{RVR['ev0']})", None, None, "0.0%")
put(RV, f"B{RVR['m0']}", "=AVERAGE(" + ",".join(f"PL!{c}{RB['om']}" for c in yrs_c) + ")", None, None, "0.0%")
put(RV, f"B{RVR['sps']}", f"=B{RVR['px']}/Val!C{VR['pm_ps']}", None, None, "0.00")
put(RV, f"B{RVR['smul']}", f"=B{RVR['eqt']}/(" + "+".join(f"Val!C{VR[k_]}" for k_, _ in PMK) + ")", None, None, "0.0")
put(RV, f"B{RVR['smod']}", f"=Val!C{VR['pm_ev']}/(" + "+".join(f"Val!C{VR[k_]}" for k_, _ in PMK) + ")", None, None, "0.0")
put(RV, f"B{RVR['rv0']}", f"=PL!{CL[5]}{RB['rev']}", None, None, "#,##0")
put(RV, f"B{RVR['w0']}", f"=Val!B{VR['wacc']}", None, None, "0.00%")
r += 1
RVR["sum"] = r
put(RV, f"A{r}", FM("現價隱含 FY2028–FY2032 營業利益率約 ", E(f'TEXT(B{RVR["m1"]},"0.0%")'), "，模型情境 B 平均 ", E(f'TEXT(B{RVR["m0"]},"0.0%")'), "；現價隱含 EV ", E(f'TEXT(B{RVR["evr"]},"#,##0")'), " 十億日圓；現價隱含 P/S ", E(f'TEXT(B{RVR["smul"]},"0.00")'), " 倍，P/S 主腿模型 ", E(f'TEXT(B{RVR["smod"]},"0.00")'), " 倍。"))
RV.column_dimensions["A"].width = 80

# =====================================================================================
# Recon：公司指引、共識與模型
# =====================================================================================
RC = S["Recon"]
put(RC, "A1", "Recon — 公司指引、市場共識與模型的差距（公司指引與共識＝Interested-party，只作對照，不進基準）", BOLD)
put(RC, "A2", "指引來源：FY2026 Q2 決算說明與簡報（2026-11-11；合併指引 2026-08-07 上修後維持）。共識：FY2026／FY2027 營收與 EPS 共識未找到（kabuyoho 取得被限流）；平均目標價 18,587.5 日圓為 2026-10-23（stockanalysis，16 家，已逾期）。公司 EBITDA+S 與本模型分部橋接同口徑；基本 EPS 的股數基礎與本模型稀釋 EPS 不同。", None)
for j, h in enumerate(["項目", "年度", "模型情境 B", "公司指引", "差距（模型 ÷ 指引 − 1）", "說明"]):
    put(RC, f"{L(j+1)}4", h, BOLD, HDR)
RCR = {}
r = 5
GUIDE = [("rev", "合併營收", PR["B"]["rev"], "g_rev26", "公司指引 4,230（+14.4%；2026-08-07 上修，11-11 維持）"),
         ("hrt", "HR Technology 營收（百萬美元）", PR["B"]["hrt_usd"], "g_hrt26", "公司 2026-11-11 上修：US$11,922m（+23.2%；US 6,970、Europe 2,530、Japan 2,410）"),
         ("stf", "Staffing 營收", PR["B"]["stf"], "g_stf26", "公司指引 1,831（H2 營收 913.4，+4.5%）"),
         ("mmt", "MMT 營收", PR["B"]["mmt"], "g_mmt26", "公司指引 605（維持初始）"),
         ("ebs", "合併 EBITDA+S", PR["B"]["ebs"], "g_ebs26", "公司指引 1,105（HR Technology 874.4，率 46.5%）；同口徑"),
         ("oi", "營業利益（IFRS）", PR["B"]["oi"], "g_oi26", "公司指引 945"),
         ("eps", "EPS：模型完全稀釋（日圓）vs 公司基本 EPS 指引", PR["B"]["eps"], "g_eps26", "公司基本 EPS 指引 543（加權平均股數約 1,390 百萬，隨買回下降）；本模型以評價日稀釋股數、不含未來買回")]
for k, lab, prow, gk, note in GUIDE:
    RCR[k] = r
    put(RC, f"A{r}", lab); put(RC, f"B{r}", "FY2026E")
    put(RC, f"C{r}", f"=PL!{CL[3]}{prow}", None, None, "#,##0.0" if k != "eps" else "#,##0.00")
    put(RC, f"D{r}", f"={I(gk)}", None, None, "#,##0.0" if k != "eps" else "#,##0.00")
    put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%"); put(RC, f"F{r}", note)
    r += 1
r += 1
RCR["h1"] = r
put(RC, f"A{r}", "上半年 FY2026 實績對模型（Verified 實績 ÷ 模型 FY2026E 全年）", BOLD); r += 1
for k, lab, act, prow in (("h1_rev", "H1 營收占模型全年", fv("rev_H1FY2026") / 1000, PR["B"]["rev"]), ("h1_ebs", "H1 EBITDA+S 占模型全年", fv("seg_cons_ebs_H1FY2026") / 1000, PR["B"]["ebs"]),
                          ("h1_oi", "H1 營業利益占模型全年", fv("oi_H1FY2026") / 1000, PR["B"]["oi"])):
    RCR[k] = r
    put(RC, f"A{r}", lab); put(RC, f"B{r}", "H1 FY2026"); put(RC, f"C{r}", f"=PL!{CL[3]}{prow}", None, None, "#,##0.0"); put(RC, f"D{r}", act, BLUE, None, "#,##0.0")
    put(RC, f"E{r}", f"=D{r}/C{r}", None, None, "0.0%")
    put(RC, f"F{r}", "欄 C＝模型全年，欄 D＝H1 實績（決算說明 p.9／p.15），欄 E＝H1 占全年；H1 FY2025 占全年：營收 48.5%、EBITDA+S 49.7%、營業利益 49.7%（Derived）")
    r += 1
r += 1
RCR["cons"] = r
put(RC, f"A{r}", "市場共識（未找到：FY2026、FY2027 營收與 EPS；平均目標價 18,587.5 日圓為 2026-10-23，16 家）", BOLD); r += 1
put(RC, f"A{r}", "共識目標價 vs 加權目標價"); put(RC, f"C{r}", f"=Val!B{VR['tp']}", None, None, "#,##0.00"); put(RC, f"D{r}", f"={I('cons_tp')}", None, None, "#,##0"); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
put(RC, f"F{r}", "共識已逾期（10-23，現價日前約 5 週）；來源誘因：賣方預估")
RCR["tpc"] = r; r += 2
RCR["sbc"] = r
put(RC, f"A{r}", "DCF（股票薪酬加回）每股價值與目標價（只作對照，不進加權目標價）", BOLD); r += 1
put(RC, f"A{r}", "標準 DCF 目標價 vs SBC 加回 DCF 目標價（日圓）"); put(RC, f"C{r}", f"=Val!B{VR['tpdcf']}", None, None, "#,##0.00"); put(RC, f"D{r}", f"=Val!B{VR['sb_tpd']}", None, None, "#,##0.00"); put(RC, f"E{r}", f"=D{r}/C{r}-1", None, None, "0.00%")
put(RC, f"F{r}", "股票薪酬占營收約 1.7%（FY2025 638 億日圓；公司 FY2026 預期 US$490m，Interested-party），加回為對照讀數")
RCR["sbc_d"] = r; r += 1
put(RC, f"A{r}", "情境 B 每股價值（評價日）：標準 vs SBC 加回"); put(RC, f"C{r}", f"=Val!C{VR['shv']}", None, None, "#,##0.00"); put(RC, f"D{r}", f"=Val!C{VR['sb_shv']}", None, None, "#,##0.00"); put(RC, f"E{r}", f"=D{r}/C{r}-1", None, None, "0.00%")
RCR["sbc_s"] = r; r += 2
RCR["rev_solve"] = r
RVS = (SENS or {}).get("reverse") or {}
put(RC, f"A{r}", "反解（第 4 條）：主導變數整本重算，使加權目標價等於現價所需的值", BOLD); r += 1
put(RC, f"A{r}", "主導變數：美國 ARPJ 年增整體平移（FY2027–FY2032 每年加上，百分點；承重最大的 Assumed 輸入之一）"); put(RC, f"C{r}", f"={I('arpj_shift')}", None, None, "0.00%"); put(RC, f"F{r}", "模型基準＝0")
RCR["sv_base"] = r; r += 1
put(RC, f"A{r}", "支持現價所需的平移（整本重算，割線法）"); put(RC, f"C{r}", RVS.get("x"), None, None, "0.00%"); put(RC, f"F{r}", "sens_recruit.py 逐次整本以 LibreOffice 重算；Derived")
RCR["sv_x"] = r; r += 1
put(RC, f"A{r}", "所需值 − 基準（百分點）"); put(RC, f"C{r}", f"=IF(C{r-1}=\"\",\"\",(C{r-1}-C{r-2})*100)", None, None, "0.00")
RCR["sv_d"] = r; r += 1
put(RC, f"A{r}", "代入所需值後的加權目標價（整本重算，日圓）與現價"); put(RC, f"C{r}", RVS.get("tp"), None, None, "#,##0.00"); put(RC, f"D{r}", f"={I('px')}", None, None, "#,##0.00"); put(RC, f"E{r}", f"=IF(C{r}=\"\",\"\",C{r}/D{r}-1)", None, None, "0.00%"); put(RC, f"F{r}", "差距應接近零")
RCR["sv_tp"] = r; r += 2
put(RC, f"A{r}", "未找到：職缺數與 ARPJ 的絕對水準、Career Scout 與 Talent Scout 的絕對使用數、AI 營收、AI 推論成本金額、Staffing 時數與安置人數與分部毛利率、使用權資產取得金額、選擇權／可轉債數量、第二來源 β、共識營收與 EPS（見研究包第 9 節）；同業會計準則與租賃處理多數未取得（Peers 頁）。", None)
RC.column_dimensions["A"].width = 70; RC.column_dimensions["F"].width = 70

# SBC 加回 DCF 讀數
for s_ in "ABC":
    c = SC[s_]
    put(V, f"{c}{VR['sb_pvx']}", f"=SUM(DCF!{CL[3]}{SBR[s_]['pv']}:{CL[9]}{SBR[s_]['pv']})", None, None, "#,##0.0")
    nop = f"(DCF!{CL[9]}{DR[s_]['nopat']}+PL!{CL[9]}{PR[s_]['rev']}*{I('sbc_pct')}*(1-{I('tax')}))*(1+$B${VR['g']})"
    tv = f"{nop}*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})*DCF!{CL[9]}7*(1+$B${VR['wacc']})^(-0.5)"
    put(V, f"{c}{VR['sb_ev']}", f"={c}{VR['sb_pvx']}+{tv}", None, None, "#,##0.0")
    put(V, f"{c}{VR['sb_shv']}", f"=({c}{VR['sb_ev']}+{c}{VR['nd']}+{c}{VR['nci']})*1000/{I('sh_dil')}", None, None, "#,##0.00")
    put(V, f"{c}{VR['sb_d12']}", f"={c}{VR['sb_shv']}*(1+$B${VR['ke']})^(({I('tp_date')}-{I('val_date')})/365)-{I('dps0')}*(({I('tp_date')}-{I('val_date')})/365)", None, None, "#,##0.00")
put(V, f"B{VR['sb_tpd']}", f"={I('tpw_A')}*B{VR['sb_d12']}+{I('tpw_B')}*C{VR['sb_d12']}+{I('tpw_C')}*D{VR['sb_d12']}", None, None, "#,##0.00")
put(V, f"B{VR['sb_tp']}", f"={I('w_dcf')}*B{VR['sb_tpd']}+(1-{I('w_dcf')})*B{VR['tpcomp']}", None, None, "#,##0.00")
put(V, f"B{VR['sb_dif']}", f"=B{VR['sb_tpd']}-B{VR['tpdcf']}", None, None, "#,##0.00")
# 合理性關卡（G3 第 3 條）
put(V, f"B{VR['z_dcf']}", f"=B{VR['tpdcf']}/B{VR['px']}", None, None, "0.00")
put(V, f"C{VR['z_dcf']}", f'=IF(OR(B{VR["z_dcf"]}<0.25,B{VR["z_dcf"]}>4),"觸發","正常")')
put(V, f"B{VR['z_ev']}", f"=MIN(B{VR['ev']}:D{VR['ev']})", None, None, "#,##0")
put(V, f"C{VR['z_ev']}", f'=IF(B{VR["z_ev"]}<0,"觸發","正常")')
put(V, f"B{VR['z_rec']}", f"=B{VR['rec']}")
put(V, f"C{VR['z_rec']}", f'=IF(OR(B{VR["rec"]}="強力放空",B{VR["rec"]}="強力買進"),"觸發","正常")')
for k_, rk_ in (("z_rev", "rev"), ("z_ebt", "ebs"), ("z_oi", "oi")):
    put(V, f"B{VR[k_]}", f"=Recon!E{RCR[rk_]}", None, None, "0.0%")
    put(V, f"C{VR[k_]}", f'=IF(ABS(B{VR[k_]})>0.1,"觸發","正常")')
put(V, f"B{VR['z_any']}", f'=IF(COUNTIF(C{VR["z_dcf"]}:C{VR["z_oi"]},"觸發")>0,"有觸發：見 README 診斷結論","無觸發")')


# =====================================================================================
# Sens
# =====================================================================================
SE = S["Sens"]
put(SE, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿以 LibreOffice 重算；加權目標價與 DCF 目標價取自重算後的 Val 頁。", BOLD)
put(SE, "A2", "相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。各案例鍵與 In 頁鍵相同；本頁值為重算值（sens_recruit.py），In 頁改過而未重跑時模型狀態顯示 STALE。", None)
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "說明", "收支關卡 B（五年，十億日圓）", "DCF 目標價", "投資建議"]):
    put(SE, f"{L(j+1)}3", h, BOLD, HDR)
SENS_KEYS = [k for k in INR if k not in NAMES_SCN]
SENS_DEF = []
for k in SENS_KEYS:
    row_ = [x for x in IN_ROWS if x[0] == k][0]
    lo, base, hi = row_[3], row_[4], row_[5]
    if lo is not None and lo != base: SENS_DEF.append((k, "低", lo, row_[1]))
    if hi is not None and hi != base: SENS_DEF.append((k, "高", hi, row_[1]))


def _cb(key_):
    return ";".join(f"rel_{k}={0.7 if key_ == 'low' else 1.5}" for k in SEGS)


COMBO = {"@ps_db": ("psm_hrt、psm_stf、psm_mmt", ";".join(f"psm_{k}={PSDB[k]}" for k in SEGS), "同業 P/S＝資料庫最近一季（2026-06-30）中位（對照現價 P/S）；其餘不變"),
         "@rel_low": ("rel_hrt、rel_stf、rel_mmt", _cb("low"), "相對倍數低案 0.7（三分部同時；＝In 頁區間下緣）"),
         "@rel_high": ("rel_hrt、rel_stf、rel_mmt", _cb("high"), "相對倍數高案 1.5（三分部同時；＝In 頁區間上緣）"),
         "@rel_json_all": ("rel_hrt、rel_stf、rel_mmt", ";".join(f"rel_{k}={RMSEG[k]['geo_base']}" for k in SEGS), "三分部 rel_mult 全取工具輸出讀數（HR Technology %.2f、Staffing %.2f、MMT %.2f；供對照，非採用值）；ps_only 與基準相同（PSG 不可算）" % tuple(RMSEG[k]["geo_base"] for k in SEGS)),
         "@rel_co_med": ("rel_hrt、rel_stf、rel_mmt", ";".join(f"rel_{k}={CO_MED}" for k in SEGS), f"全公司對『分部加權同業 P/S』的歷史中位 {CO_MED:.3f}（{CO_N} 季，範圍 {CO_MIN:.2f}–{CO_MAX:.2f}）乘在分部加總上（＝三分部同取 {CO_MED:.3f}；供對照，非採用值）"),
         "@rel_v01_old": ("rel_hrt、rel_stf、rel_mmt", f"rel_hrt={RMSEG['hrt']['geo_base']};rel_stf=1.0;rel_mmt={RMSEG['mmt']['geo_base']}", "舊口徑對照（修正前 v0.1）：HR Technology、MMT 取全公司歷史讀數、Staffing 1.00（重複扣除，非採用值）"),
         "@cost_prop": ("c_h2、cg27、cg32", "c_h2=0.12;cg27=0.10;cg32=0.06", "HR Technology 成本隨營收成長（不享規模經濟，G3 第 1 條下緣：近似全期持平利益率）"),
         "@ptok_price": ("ptok、arpj_shift", f"ptok={tk_sol};arpj_shift=0.02", "價格與成本聯動：token 價格取 Sol 級（高案），同時 ARPJ 年增 +2 個百分點（成本轉嫁）"),
         "@ptok_route": ("ptok、route_cheap", f"ptok={tk_sol};route_cheap=0.7", "模型組合：token 價格取 Sol 級，但 70% token 路由到 Luna 級便宜模型"),
         "@ai_zero": ("rep_*、lift_*、js_u0、em_n", ";".join([f"{k}_{x}=0" for k in ("rep_hrt", "lift", "rep_stf", "rep_mmt") for x in "ABC"] + ["js_u0=0", "em_n=0"]), "AI 影響全部歸零（人力替代、AI 增量與代理推論成本；三情境同時）")}
for ck, (kt, vv_, lab_) in COMBO.items():
    SENS_DEF.append((ck, "聯動", vv_, lab_))
r = 4
SE_ROWS = []
sj = (SENS or {}).get("cases", {})
for k, side, v, lab in SENS_DEF:
    put(SE, f"A{r}", f"{lab}" if k.startswith("@") else (f"{lab}：{side}（上界：只動成本一邊，未連動價格與路由）" if (k == "ptok" and side == "高") else f"{lab}：{side}"))
    put(SE, f"B{r}", f"基準 → {v}")
    put(SE, f"C{r}", side)
    cs = sj.get(f"{k}|{side}")
    if cs:
        put(SE, f"D{r}", cs["tp"], None, None, "#,##0.00"); put(SE, f"H{r}", cs["gate"], None, None, "#,##0.0")
        put(SE, f"I{r}", cs["dcf"], None, None, "#,##0.00"); put(SE, f"J{r}", cs["rec"])
    put(SE, f"E{r}", f"=IF(D{r}=\"\",\"\",D{r}/$D$BASEROW-1)", None, None, "0.0%")
    put(SE, f"F{r}", COMBO[k][0] if k.startswith("@") else k)
    put(SE, f"G{r}", ("重算值（sens_recruit.py；聯動案例）" if k.startswith("@") else "重算值（sens_recruit.py）") if cs else "未重算")
    SE_ROWS.append(r)
    r += 1
SE_END = r - 1
r += 1
SE_BASE = r
put(SE, f"A{r}", "基準加權目標價（日圓）")
put(SE, f"D{r}", f"=Val!B{VR['tp']}", None, None, "#,##0.00")
for rr_ in SE_ROWS:
    SE[f"E{rr_}"].value = SE[f"E{rr_}"].value.replace("BASEROW", str(SE_BASE))
r += 1
SE_STALE = r
put(SE, f"A{r}", "Sens 重跑時的基準加權目標價（日圓）")
put(SE, f"D{r}", (SENS or {}).get("base_tp"), None, None, "#,##0.00")
r += 1
num_inputs = [(k, [x for x in IN_ROWS if x[0] == k][0]) for k in INR]
SE_FP = r
put(SE, f"A{r}", "In 頁輸入指紋（現值：基準欄 E 數值型輸入的加權和）")
fp_terms = []
for i_, (k, row_) in enumerate(num_inputs):
    if isinstance(row_[4], (int, float)):
        fp_terms.append(f"{(i_ % 7) + 1}*In!E{INR[k]}")
fp_terms += [f"{(i_ % 4) + 1}*Peers!C{PS0 + i_}" for i_ in range(len(PSROWS))]
put(SE, f"D{r}", "=" + "+".join(fp_terms), None, None, "0.000000")
r += 1
SE_FP0 = r
put(SE, f"A{r}", "In 頁輸入指紋（Sens 重跑時）")
put(SE, f"D{r}", (SENS or {}).get("fp"), None, None, "0.000000")
r += 1
SE_STATUS = r
put(SE, f"A{r}", "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 sens_recruit.py）")
put(SE, f"D{r}", f'=IF(ABS(D{SE_FP}-D{SE_FP0})<0.000001,"CURRENT","STALE")')
r += 1
SE_BID = r
fp_val = sum(((i_ % 7) + 1) * row_[4] for i_, (k, row_) in enumerate(num_inputs) if isinstance(row_[4], (int, float)))
fp_val += sum(((i_ % 4) + 1) * PSROWS[i_][3] for i_ in range(len(PSROWS)))
BUILD_ID = "recruit-v%s-%s" % (VER, hashlib.sha1(f"{fp_val:.6f}".encode()).hexdigest()[:10])
put(SE, f"A{r}", "build_id（README、Sens、HTML 三處相同）")
put(SE, f"D{r}", BUILD_ID)
r += 2
SE_TORN = r
put(SE, f"A{r}", "龍捲風圖說明：|相對基準| ≥ 10% 的案例列在前，未達者摺疊；全部案例見上表。", None)
SE.column_dimensions["A"].width = 60


# =====================================================================================
# README（含 hero 與重點觀察：公式組字）
# =====================================================================================
from proto_recruit import PROTO, TITLE as PROTO_TITLE
import diag_recruit
RD = S["README"]
T = lambda ref, f: f'TEXT({ref},"{f}")'
Vb = lambda k, col="B": f"Val!{col}{VR[k]}"
_sjc = (SENS or {}).get("cases", {})
_pxv = OVR.get("px", PXC["close"])
def _sc2(key):
    if key == "@base":
        return None if not SENS else (SENS["base_tp"], SENS["base_tp"] / _pxv - 1, "")
    c_ = _sjc.get(key)
    return None if not c_ else (c_["tp"], c_["tp"] / _pxv - 1, c_["rec"])
DIAG_PARTS = diag_recruit.parts(dict(E=E, T=T, Vb=Vb, I=I, sc=_sc2, px=_pxv, co_med=CO_MED, reverse=(SENS or {}).get("reverse"), RVR=RVR, PS0=PS0, PSN=len(PSROWS)))
put(RD, "A1", FM("Recruit Holdings（6098）個股模型 v", VER, "｜build_id ", E(f"Sens!D{SE_BID}"), "｜資料截止日 ", E(T(I("data_date"), "yyyy-mm-dd")), f"｜成品日 {BUILDDATE.isoformat()}｜股價基準日 ", E(T(I("px_date"), "yyyy-mm-dd")),
                 "｜評價日 ", E(T(I("val_date"), "yyyy-mm-dd")), "｜目標時點 ", E(T(I("tp_date"), "yyyy-mm-dd")), f"（本版未做先驗；Tokenomics 快照 {TKV}；單位經濟模組在 In 頁自建，待 unit_economics 擴充）"))
put(RD, "A2", FM("v0.3 要點（2026-12-24，全面複核）：HR Technology 三個區域的 FY2026 成長改用公司 11-11 指引；現金改用公司定義的 Gross cash；9-30 至評價日的自由現金流滾入淨現金；同業法不扣非控制權益、改除基本股數；FY2027 起的美元營收改用現價日即期匯率換算。2026-11-18 宣布出售學習事業（スタディサプリ，2027-04-01 交割，金額未公布）未入模型。v0.2 要點（G14，2026-12-03）：(1) 市場輸入全批統一改讀共用資料檔，建置程式不寫死：現價 data/px/", PXF, "、rf data/market_params_", PX.DATE, ".json（日本 10 年期，", RFDATE.isoformat(), "）、同業現價 P/S relmult_hist/out/", PPF, "、歷史相對倍數 relmult_hist/out/recruit.json（方法 ", RM_METHOD, "）；現價日 ", PXDATE.isoformat(), "（v0.1 為 2026-11-27）。",
                 "匯率 FY2026 用公司揭露的上半年平均 159.2，FY2027 起用現價日即期（fx_fwd）。(2) 終值折現年數已量測：模型 ", E(T(Vb("tvyr_m"), "0.0000")), " 年，評價日到 FY2032 年度年底 ", E(T(Vb("tvyr_c"), "0.0000")), " 年，差只因兩個閏日，未修改（Val 頁 0.1a）。(3) 財報實績：截至 2026-12-24 無新季度實績（最新為 FY2026 第 2 季決算 2026-11-11；第 3 季 2026-12-31 才結束），未滾入。",
                 "(4) rel_mult 三分部維持 1.00（Assumed），分部相對倍數 v2 讀數只列 Peers 與 Sens 對照；ERP 低／高案例仍在 Sens。(5) 影響拆解見資料夾 README。前版要點：v0.1（G11，2026-11-29）第二批新次產業樣板（人資）。命題＝人力替代率 × 招聘量：HR Technology 以美國日均職缺 × ARPJ（原型 A 變形）驅動，AI 配對提高每職缺營收為增量、企業少招人與 AI 代理繞過為侵蝕；Staffing 為原型 L；MMT 簡化。",
                 "分部依最新口徑（HR Technology、Staffing、MMT；2025-04-01 起 HR Solutions 移入 HR Technology、Matching & Solutions 更名 MMT，FY2024、FY2025 為公司重編值，FY2023 為舊口徑）。Comparable 主腿＝分部同業 P/S × rel_mult（三分部皆取 1.00，理由見 In 頁）；DCF 與 Comparable 各 50%，三情境只在 AI 驅動分化。未做項目：先驗、Tokenomics 自用 AI 讀法與 Wattonomics 對照（不適用）、三層協調（不適用）、EV／EBITDA 同業對照列（未取同業 EBITDA）。"))
put(RD, "A3", "命題：AI 進入招聘與人力服務後，每單位營收的變化＝AI 帶來的營收增量（AI 配對提高每職缺營收 ARPJ）減去營收侵蝕（企業少招人、AI 代理繞過付費曝光、派遣與安置時數被取代、MMT 流量被分流）減去向模型商購買的推論成本；本模型以三情境檢驗淨效果的正負與大小。人力替代率與招聘量是承重變數。")
put(RD, "A4", FM("核心問題：FY2032E 的 AI 淨效果（營業利益）在情境 A／B／C 分別為 ", E(T(Vb("ai_B", "B"), "#,##0.0")), "／", E(T(Vb("ai_B", "C"), "#,##0.0")), "／", E(T(Vb("ai_B", "D"), "#,##0.0")), " 十億日圓；基準下 AI 配對的價格增量是否足以抵銷招聘量流失。"))
put(RD, "A5", FM("投資建議：", E(Vb("rec")), "——在三情境權重 ", E(T(I("tpw_A"), "0%")), "／", E(T(I("tpw_B"), "0%")), "／", E(T(I("tpw_C"), "0%")), "、同業中位 P/S × rel_mult（Comparable 主腿）的基準假設下；加權目標價 ", E(T(Vb("tp"), "#,##0")),
                 " 日圓，上檔空間 ", E(T(Vb("up"), "+0.0%;-0.0%")), "（現價 ", E(T(I("px"), "#,##0")), "，", E(T(I("px_date"), "yyyy-mm-dd")), " 收盤，單一來源）；收支關卡：", E(Vb("gate_chk")), "。"))
put(RD, "A6", FM("重點觀察 1：加權目標價 ", E(T(Vb("tp"), "#,##0")), "＝DCF ", E(T(Vb("tpdcf"), "#,##0")), " × ", E(T(I("w_dcf"), "0%")), "＋Comparable（P/S 主腿）", E(T(Vb("tpcomp"), "#,##0")), " × ", E(T("1-" + I("w_dcf"), "0%")),
                 "；情境 A／B／C 為 ", E(T(Vb("t_A"), "#,##0")), "／", E(T(Vb("t_B"), "#,##0")), "／", E(T(Vb("t_C"), "#,##0")), "。同業 P/S 為 Analogy，rel_mult 三分部皆取 1.00（Assumed），β 為單一來源（Blume 調整）。"))
put(RD, "A7", FM("重點觀察 2：現價隱含 FY2028–FY2032 營業利益率 ", E(T(f"RevDCF!B{RVR['m1']}", "0.0%")), "，模型情境 B 為 ", E(T(f"RevDCF!B{RVR['m0']}", "0.0%")), "；DCF 的永續價值占 EV ", E(T(Vb("tvsh", "C"), "0%")), "；本公司現行 P/S ", E(T(Vb("c_ps"), "0.00")), " 倍對同業原始加權中位 ", E(T(Vb("c_psp"), "0.00")), " 倍。"))
put(RD, "A8", FM("重點觀察 3：FY2032E AI 淨效果（營業利益）A／B／C＝", E(T(Vb("ai_B", "B"), "#,##0.0")), "／", E(T(Vb("ai_B", "C"), "#,##0.0")), "／", E(T(Vb("ai_B", "D"), "#,##0.0")), " 十億日圓；情境 B 推論成本 FY2032E ",
                 E(T(f"PL!{CL[9]}{PR['B']['inf']}", "0.0")), " 十億日圓（占營收 ", E(T(f"PL!{CL[9]}{PR['B']['inf']}/PL!{CL[9]}{PR['B']['rev']}", "0.00%")), "）：推論成本不是承重項，人力替代率與 ARPJ 才是。"))
put(RD, "A9", FM("重點觀察 4：FY2026E 模型營收 ", E(T(f"Recon!C{RCR['rev']}", "#,##0")), " 十億日圓，對公司指引 ", E(T(f"Recon!D{RCR['rev']}", "#,##0")), " 為 ", E(T(f"Recon!E{RCR['rev']}", "+0.0%;-0.0%")), "；EBITDA+S 對指引 ", E(T(f"Recon!E{RCR['ebs']}", "+0.0%;-0.0%")),
                 "；營業利益對指引 ", E(T(f"Recon!E{RCR['oi']}", "+0.0%;-0.0%")), "（指引為 Interested-party，只作對照）。"))
put(RD, "A10", FM("重點觀察 5：收支關卡（FY2026–FY2030 FCFF 扣稅後利息與股利）A／B／C＝", E(T(Vb("gate_A"), "#,##0")), "／", E(T(Vb("fcf_gate"), "#,##0")), "／", E(T(Vb("gate_C"), "#,##0")), " 十億日圓；WACC ", E(T(Vb("wacc"), "0.00%")), "，永續成長率 ", E(T(Vb("g"), "0.0%")), "（標準預設 3%，本模型改 2%，見下）。"))
put(RD, "A11", FM("橫幅：", E(Vb("rec")), "；加權目標價 ", E(T(Vb("tp"), "#,##0")), " 日圓（上檔空間 ", E(T(Vb("up"), "+0.0%;-0.0%")), "，現價 ", E(T(I("px"), "#,##0")), "）。三情境 AI 淨效果分化（人力替代率、ARPJ 增量、Staffing 替代、MMT 分流）；β、職缺與 ARPJ 路徑、token 用量為 Assumed 或單一來源。賣方平均目標價 ",
                  E(T(I("cons_tp"), "#,##0")), "（", E(T(I("cons_date"), "yyyy-mm-dd")), "，已逾期）。"))
put(RD, "A13", FM("情境分化依據：A／B／C 只在四個 AI 驅動分化——HR Technology 人力替代率（A ", E(T(I("rep_hrt_A"), "0%")), "／B ", E(T(I("rep_hrt_B"), "0%")), "／C ", E(T(I("rep_hrt_C"), "0%")), "）、AI 配對 ARPJ 增量（", E(T(I("lift_A"), "0%")), "／", E(T(I("lift_B"), "0%")), "／", E(T(I("lift_C"), "0%")),
                  "）、Staffing 替代率（", E(T(I("rep_stf_A"), "0%")), "／", E(T(I("rep_stf_B"), "0%")), "／", E(T(I("rep_stf_C"), "0%")), "）、MMT 分流（", E(T(I("rep_mmt_A"), "0%")), "／", E(T(I("rep_mmt_B"), "0%")), "／", E(T(I("rep_mmt_C"), "0%")),
                  "）。依據：公司只揭露 AI 推薦應徵占比約 70% 與 Career Scout／Talent Scout 季增幅（Interested-party，無絕對數與營收歸因），無量化 AI 營收，也無 token 量；美國職缺與 ARPJ 的年增是唯一可觀測的量價拆分（FY2025 職缺 −7%、ARPJ +17%；H1 FY2026 −3%、+37%）。分化幅度為判斷，不是觀測值。其他成長三情境相同。"))
put(RD, "A14", FM("與標準規格的偏離：(1) 永續成長率用 ", E(T(I("g_tv"), "0.0%")), "（標準預設 3%），因日本名目成長與 JGB 10 年期 ", E(T(I("rf"), "0.00%")), " 下 3% 偏高；(2) β ", E(T(I("beta"), "0.000")), " 為資料商單一來源（原始 0.99）經 Blume 調整（0.67 × 原始 ＋ 0.33），未取得第二來源；(3) 資產負債表取 2026-09-30，現價取 ",
                  E(T(I("px_date"), "yyyy-mm-dd")), "；(4) 非控制權益占權益不到 1%，DCF 腿以帳面 × ", E(T(I("nci_mult"), "0.0")), " 倍估值（P/S 腿不扣）；(5) 三分部 rel_mult 皆取 1.00（偏離 G5 讀 JSON geo_base：JSON 為 Recruit 全公司序列，全公司被低利潤 Staffing 稀釋，套到高利潤 HR Technology 重複扣一次、套到 Staffing 重複計入 HR Technology 溢價；G3 第 4 條退路；見 In 頁與 Peers 頁），三分部工具讀數與全公司歷史中位只在 Sens 對照；",
                  "(6) 股數：封面發行股數 − 庫藏 ＋ 信託股 ×（1 − 不稀釋比例 ", E(T(I("rsu_forf"), "0.0%")), "，Assumed）＋ 選擇權庫藏股法（未取得，記 0）；庫藏股授權餘額不入股數；(7) 淨債務含全部 IFRS 16 租賃負債（與 FCFF 資本支出含使用權資產取得一致），現金取公司定義 Gross cash 9,882 億日圓（含短期金融資產，組成未取得；低端只計現金及約當現金 8,728 億日圓）；",
                  "(8) HR Technology 利益以美元計價成本結構（固定＋變動）延伸（G3 第 1 條，證據：H1 成本年增僅 +2.6%），Sens 保留成本隨營收成長的下緣；(9) FY2026 匯率用上半年平均 159.2，FY2027 起用現價日即期。"))
put(RD, "A15", "不適用：Tokenomics 自用 AI 讀法 2 與 Wattonomics 對照（Recruit 不自建算力，只向模型商購買推論，推論成本讀 Tokenomics 快照的市場價名稱）；三層協調（Coord 頁、C0、兩讀數）：非 Siliconomics 覆蓋；EV／EBITDA 同業對照列：未取得同業 EBITDA，未做。")
put(RD, "A16", "已知限制（未找到／未查）：美國職缺數與 ARPJ 的絕對水準（只有年增）；Career Scout、Talent Scout 絕對使用數、AI 營收與 AI 推論成本金額、token 量；Staffing 時數、安置人數與分部毛利率；使用權資產取得金額；選擇權、可轉債數量；β 第二來源；FY2026、FY2027 營收與 EPS 共識；同業會計準則與租賃處理（多數）；歐洲及其他、日本的職缺與 ARPJ；FY2023 以前重編口徑（FY2023 舊口徑不可與 FY2024 起比較 HR Technology 與 MMT）。")
put(RD, "A17", "共通必修 G2 十條落實：(1) 每任務 token 無公司揭露可校準，維持 Assumed 並標明；token 價格層級標 Analogy。(2) ptok 高案標上界，另列價格與成本聯動、模型組合兩個案例。(3) 營業成本率、分部 EBITDA+S 率（Staffing、MMT）基準持平於最近四季；HR Technology 依成本結構延伸（G3 第 1 條，有證據）並列成本隨營收成長下緣。(4) 股數以決算說明封面為主來源，含信託股與選擇權庫藏股法欄位。(5) 淨債務口徑明寫（含租賃負債，現金淨額為負債）。(6) Comparable 主腿為 P/S（G6）。(7) Val 頁有估值評等、入不敷出判定用、投資建議三列。(8) 日期、指引、落差歸因由公式組字。(9) 反解寫在 Recon。(10) 逾期標示在 Peers 與 Val。")
put(RD, "A18", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", BOLD)
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"]):
    put(RD, f"{L(j+1)}19", h, BOLD, HDR)
MAP = [("In→PL", "美國職缺年增、ARPJ 年增、歐洲與日本成長、匯率", "HR Technology 營收基準（美元）→ 日圓", "職缺指數 × ARPJ 指數；ARPJ↑→營收↑，職缺↓→營收↓"),
       ("In→PL", "人力替代率、ARPJ 增量（三情境）", "AI 侵蝕與 AI 增量", "替代率↑→招聘量↓；AI 配對→ARPJ↑"),
       ("In→PL", "Staffing 成長、替代率；MMT 成長、分流", "Staffing、MMT 營收", "營收基準 ×（1 − 替代或分流 × 爬升）"),
       ("In→PL", "AI 代理使用者、互動次數、任務倍數、token 價格（Tokenomics）、匯率", "推論成本（求職者與雇主代理）", "用量↑或單價↑→成本↑，計入 HR Technology 與營業成本"),
       ("In→PL", "HR Technology 成本年增、分部 EBITDA+S 率、折舊、股票薪酬、其他營業費用", "分部 EBITDA+S → 營業利益", "營業利益＝EBITDA+S − 折舊攤銷 − 股票薪酬 − 其他營業費用淨額"),
       ("PL→DCF", "營業利益、折舊、資本支出、營運資金", "FCFF 與現值", "FCFF＝NOPAT＋折舊−資本支出−營運資金增加"),
       ("DCF／PL→Val", "WACC、永續成長率、分部 P/S 與 rel_mult", "DCF 目標價、Comparable 目標價、加權目標價", "兩法依權重加權；評等依上檔空間與收支關卡"),
       ("Val→Sens", "每個有區間的輸入", "加權目標價相對基準", "一次改一個輸入，整本重算")]
for i_, rowv in enumerate(MAP):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{20+i_}", v)
put(RD, "A29", "市場資料日期、失效條件與風險登錄", BOLD)
put(RD, "A30", FM("市場資料日期：現價 ", E(T(I("px_date"), "yyyy-mm-dd")), f" 收盤（software_ai/data/px/{PXF}，Yahoo Finance 日線，單一來源）；JGB 10 年 ", E(T(I("rf"), "0.000%")), "（財務省，", E(T(I("rf_date"), "yyyy-mm-dd")), "，", E(Vb("o_rf", "C")), "）；賣方平均目標價 ", E(T(I("cons_date"), "yyyy-mm-dd")), "（", E(Vb("o_cons", "C")),
                  "）；同業 P/S 價格日最舊 ", E(T(Vb("o_peer"), "yyyy-mm-dd")), "（", E(Vb("o_peer", "C")), "）。"))
put(RD, "A31", "主要失效條件", BOLD)
put(RD, "A32", FM("(1) 美國日均職缺年增低於 −10% 且 ARPJ 年增降到 +10% 以下（H1 FY2026 為 −3%／+37%）：情境 C 的替代率假設需上調。(2) Career Scout、Talent Scout 絕對使用數與 AI 營收揭露後，與 Assumed 區間（求職者代理 ", E(T(f"In!D{INR['js_u0']}", "0.0")), "–", E(T(f"In!F{INR['js_u0']}", "0.0")),
                  " 百萬人）顯著不同。(3) HR Technology EBITDA+S 率回落到 40% 以下（成本年增超過 8%）。(4) 同業 P/S 逾期列更新後，Comparable 重算。"))
put(RD, "A33", "風險登錄", BOLD)
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"]):
    put(RD, f"{L(j+1)}34", h, BOLD, HDR)
RISKS = [("求職者 AI 代理大量自動投遞、雇主 AI 篩選繞過付費職缺", "是（HR Technology 人力替代率）", "公司法說會口頭提及，無統計", "美國職缺與 ARPJ 年增、Sponsored Jobs 營收占比"),
         ("白領派遣與安置被 AI 取代", "是（Staffing 替代率）", "歐美澳 H1 +18%（含匯率）尚無替代跡象", "歐美澳年增對 Randstad、Manpower"),
         ("推論成本上升", "是", "讀 Tokenomics 市場價；高案 Sol 級", "代理使用者數與互動次數"),
         ("匯率（日圓兌美元；約四成營收與近六成 EBITDA+S 為美元計價）", "否（FY2026 用上半年平均、FY2027 起用現價日即期；Sens fx_fwd 140／170）", "證據邊界內不預測匯率", "USD／JPY"),
         ("庫藏股與資本回報", "否（價值中性）", "授權餘額 1,523.75 億日圓至 2027-03-31；以公平價買回不改每股價值，已買回部分已反映在庫藏股與現金", "股數、現金與買回進度"),
         ("MMT 的送客流量被 AI 代理分流", "是（MMT 分流，小幅）", "公司未揭露流量", "Lifestyle、Housing 年增")]
for i_, rowv in enumerate(RISKS):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{35+i_}", v)
put(RD, "A42", FM("合理性關卡診斷（G3 第 3 條）：DCF 目標價 ÷ 現價 ", E(T(Vb("z_dcf"), "0.00")), "、三情境最小 EV ", E(T(Vb("z_ev"), "#,##0")), " 十億日圓、投資建議 ", E(Vb("rec")), "、FY2026E 營收／EBITDA+S／營業利益對指引差距 ", E(T(Vb("z_rev"), "+0.0%;-0.0%")), "／", E(T(Vb("z_ebt"), "+0.0%;-0.0%")), "／", E(T(Vb("z_oi"), "+0.0%;-0.0%")),
                  "；關卡狀態：", E(Vb("z_any")), "。", *DIAG_PARTS))
put(RD, "A43", FM("相對倍數（G5 第 1 條）：三分部 rel_mult 皆取 1.00（HR Technology ", E(T(I("rel_hrt"), "0.00")), "、Staffing ", E(T(I("rel_stf"), "0.00")), "、MMT ", E(T(I("rel_mmt"), "0.00")), "；Assumed，區間 0.7–1.5）。工具輸出讀數僅供對照：HR Technology ", E(T("Peers!B6", "0.00")), "、Staffing ", E(T("Peers!B7", "0.00")), "、MMT ", E(T("Peers!B8", "0.00")), "。",
                  "原因：JSON 的本公司序列為 Recruit 全公司（被低利潤 Staffing 稀釋），對各分部同業的歷史相對值套到高利潤分部等於重複扣除，分部間不同質（README 複製規則 (4)）。對照：全公司對『分部加權同業 P/S』的歷史中位 ", f"{CO_MED:.3f}", " 乘在加總上（見 Sens 頁 @rel_co_med）；現行同業中位 ", E(T(I("psm_hrt"), "0.00")), " 倍（HR Technology）對本公司 ", E(T(Vb("c_ps"), "0.00")), " 倍。"))
put(RD, "A44", FM("Comparable 口徑（G6）：主腿 P/S 以市值為分子，結果已是母公司股東價值（含淨現金），不扣非控制權益與淨債務、不另加現金，除以基本流通股數；DCF 由 EV 加回淨現金 ", E(T(f"-{I('nd0')}", "#,##0")), " 十億日圓。同業 P/S 價格日最舊 ", E(T(f"MIN(Peers!$D${PS0}:$D${PS0 + len(PSROWS) - 1})", "yyyy-mm-dd")), "，逾期 ", E(f'COUNTIF(Peers!$E${PS0}:$E${PS0 + len(PSROWS) - 1},"逾期")'),
                  " 列（共 ", str(len(PSROWS)), " 列）。分部營收只含 HR Technology、Staffing、MMT，Adjustments 淨額（分部間消除，約 −29 十億日圓）未計。"))
put(RD, "A41", FM("DCF 與 Comparable 落差歸因（情境 B）：Comparable（P/S 主腿）", E(T(Vb("pm_ps", "C"), "#,##0")), " − DCF ", E(T(Vb("dcf12", "C"), "#,##0")), " ＝ ", E(T(Vb("g_tot"), "+#,##0;-#,##0")), " 日圓／股：倍數 ", E(T(Vb("g_mult"), "+#,##0;-#,##0")), "、槓桿（淨現金 DCF 加回而 P/S 不加）", E(T(Vb("g_lev"), "+#,##0;-#,##0")), "、時點 ", E(T(Vb("g_time"), "+#,##0;-#,##0")),
                  "、股票薪酬 ", E(T(Vb("g_sbc"), "+#,##0;-#,##0")), "。P/S 主腿使用加權 P/S ", E(T(Vb("g_sum"), "0.00")), " 倍（含 rel_mult），DCF 隱含 ", E(T(Vb("g_imp"), "0.00")), " 倍；本公司現行 P/S ", E(T(Vb("c_ps"), "0.00")), " 倍；主腿採用 P/S 對現行的隱含重估 ", E(T(Vb("c_rr"), "+0%;-0%")), "。"))
put(RD, "A46", f"工作表：README／In／Q／PL／DCF／Val／Peers／RevDCF／Recon／Sens／Sources。成品 dist/{BUILDDATE.strftime('%Y%m%d')}_Recruit個股模型_v{VER}.xlsx 與 .html。")
put(RD, "A45", "股數與庫藏股處理：發行 1,472.504 百萬股、庫藏 86.326 百萬股（含 BIP／ESOP 信託 41.858 百萬股；另扣 10–11 月買回 1.167 百萬股），流通股 1,385.011 百萬股；稀釋股數＝流通股 ＋ 信託股 ×（1 − 不稀釋比例）（公司 H1 FY2026 稀釋與基本加權平均股數差 14.0 百萬，作為不稀釋比例的證據）。累計買回 1,976.25 億日圓（至 2026-11-30，17.52 百萬股），授權上限 3,500 億日圓、期限至 2027-03-31：已買回部分已在庫藏股與現金中反映；未買回餘額 1,523.75 億日圓視為價值中性（以公平價買回，每股價值不變），不調整股數也不計入 FCFF。EPS 以評價日股數計，未模擬未來買回（公司 EPS 指引含買回，故模型 EPS 對指引偏低）。")
for rr_ in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 14, 15, 16, 17, 30, 32, 41, 42, 43, 44, 45, 46):
    RD[f"A{rr_}"].alignment = Alignment(wrap_text=True, vertical="top")
rr_ = 47
put(RD, f"A{rr_}", PROTO_TITLE, BOLD); rr_ += 1
for h_, tx_ in PROTO:
    put(RD, f"A{rr_}", (h_ + "：" if h_ else "") + tx_, None, None, None, True); rr_ += 1
put(RD, f"A{rr_ + 1}", "量測到的事實與自訂假設分列：事實（Verified）＝合併與分部損益、區域美元營收、折舊、股票薪酬、股數、庫藏股、現金、租賃、現價、JGB；公司自揭 KPI 與指引（Interested-party）＝職缺與 ARPJ 年增、AI 使用指標、FY2026 指引、β（資料商）、賣方目標價；自訂假設（Assumed）＝In 頁全部黃底列（成長路徑、人力替代率、ARPJ 增量、AI 代理使用量、token 用量、成本年增、匯率、永續成長率、ERP、Staffing rel_mult）。", None, None, None, True)
RD.column_dimensions["A"].width = 120
RD.column_dimensions["B"].width = 36; RD.column_dimensions["C"].width = 36; RD.column_dimensions["D"].width = 36

SO = S["Sources"]
put(SO, "A1", "Sources — 來源與版本", BOLD)
for i_, (a, b_) in enumerate([("事實總帳", "data/facts_recruit.csv、data/research_recruit.md（facts_recruit.py 為單一來源）"), ("Tokenomics 快照", f"data/tokenomics_snapshot_v22.6.json（{TKV}；import_tokenomics.py --check 通過）"),
                              ("官方報告", "Recruit Holdings 決算說明、決算短信、簡報、法說會逐字稿（FY2025 Q4 至 FY2026 Q2）；URL 見 facts_recruit.csv 出處欄"), ("現價與利率", f"software_ai/data/px/{PXF}（Yahoo Finance 日線收盤）；software_ai/data/market_params_{PX.DATE}.json（財務省 jgbcme.csv）"),
                              ("同業 P/S", f"software_ai/data/relmult_hist/out/{PPF}（由 peer_ps.d/{PX.DATE}/recruit.csv 產生；Peers 頁逐列價格日）；歷史相對倍數 software_ai/data/relmult_hist/out/recruit.json（方法 {RM_METHOD}）"), ("共識與 β", "stockanalysis.com 統計頁（2026-10-23，過期）")]):
    put(SO, f"A{3+i_}", a); put(SO, f"B{3+i_}", b_)

ROWMAP = {"CO_W": CO_W, "IN": INR, "PR": PR, "IX": IX, "RID": RID, "VR": VR, "RVR": RVR, "RCR": RCR, "DR": DR, "SE_ROWS": SE_ROWS, "SE_BASE": SE_BASE, "SE_STALE": SE_STALE, "SE_STATUS": SE_STATUS,
          "SE_BID": SE_BID, "SE_END": SE_END, "SE_TORN": SE_TORN, "STDH": STDH, "STD_NOTE": STD_NOTE, "PLSUM": PLSUM, "HR": HR, "SCN_ROWS": SCN_ROWS, "SE_FP": SE_FP, "BUILD_ID": BUILD_ID, "PS0": PS0, "PS_N": len(PSROWS),
          "SENS_DEF": [(k, s_, str(v)) for k, s_, v, _ in SENS_DEF], "IN_LAST": IN_LAST, "PSMED": PSMED, "RMROW": RMROW, "PROTO_N": len(PROTO)}
if os.environ.get("ROWMAP"):
    json.dump(ROWMAP, open(os.environ["ROWMAP"], "w", encoding="utf-8"), ensure_ascii=False, indent=1)
wb.save(OUT)
print("saved", OUT, BUILD_ID)
