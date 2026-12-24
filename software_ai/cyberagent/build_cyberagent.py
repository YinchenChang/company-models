#!/usr/bin/env python3
"""CyberAgent（4751）個股模型 v0.1：命題（原型 A 按廣告計價的單位經濟；廣告代理＝按佣金／人力，遊戲分部另列驅動）
＋官方營收分部 → 損益 → DCF／P/S 分部加總 → 目標價。

用法：
  python3 software_ai/cyberagent/build_cyberagent.py <raw.xlsx> [--sens sens.json] [--set key=value ...]
  （--set 只改 In 頁基準欄 E，供 sens_cyberagent.py 逐案整本重算用）
本版未做先驗（工作單 G 節）。金額＝十億日圓，除非另註。FY＝9 月制（FY2026＝2025-10～2026-09，已結束；FY2027＝2026-10～2027-09）。
所有歷史數字取自 data/facts_cyberagent.csv 的事實列（facts_cyberagent.py 為其產生器；Q 頁複寫），來源與標記逐列寫在 Q 頁。
"""
import datetime, hashlib, importlib.util, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import facts_cyberagent as FX

VER = "0.3"
BUILDDATE = datetime.date(2026, 12, 24)
FYE = datetime.date(2027, 9, 30)

# G14：市場輸入一律在建置時讀共用資料檔（不寫死、不留副本）：現價與匯率、rf（software_ai/data/tools/px.py）、
# 同業現價 P/S、歷史相對倍數（方法 v2）。下列「MKT」區塊是建置程式唯一讀市場輸入之處。
DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(DATA, "tools", "px.py")); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
# ---- MKT 區塊開始 ----
PXC, RFC, FXC = PX.close("CYBERAGENT"), PX.rf("JP"), PX.fx("USDJPY")
PXDATE = datetime.date.fromisoformat(PXC["date"])
RFDATE = datetime.date.fromisoformat(RFC["date"])
PPF = os.environ.get("CA_PEER_PS_FILE") or ("peer_ps_%s_cyberagent.json" % PX.DATE)     # 影響拆解用：環境變數指向較舊的同業現價檔
# ---- MKT 區塊結束 ----
PXF = "closes_%s.csv" % PX.DATE
VALDATE = PXDATE
_wd = lambda a, b: sum(1 for i in range(1, (b - a).days + 1) if (a + datetime.timedelta(days=i)).weekday() < 5)   # 相差營業日（只扣週末，同 NETWORKDAYS−1）
RF_LAG = _wd(RFDATE, PXDATE)
RF_FLAG = f"較現價日早 {RF_LAG} 個營業日，" + ("逾 2 個營業日門檻，標示逾期" if RF_LAG > 2 else "未逾期")
RF_NOTE = re.sub(r"，早現價日[^。]*。", "。", RFC["note"] or "")   # 共用檔備註的「早現價日」是對該檔擷取時的現價日，這裡改用本檔現價日計算
DATADATE = PXDATE          # 財報事實截止＝FY2026 全年（2026-11-11 發布）；2026-12-02 前無新季度實績（見 README）
TGT = datetime.date(PXDATE.year + 1, PXDATE.month, PXDATE.day)

args = sys.argv[1:]
OUT = args[0]
SENS = json.load(open(args[args.index("--sens") + 1], encoding="utf-8")) if "--sens" in args else None
OVR = {}
for i, a in enumerate(args):
    if a == "--set":
        k, v = args[i + 1].split("=", 1)
        OVR[k] = datetime.date.fromisoformat(v) if k.endswith("_date") else float(v)
if "px_date" in OVR:        # 影響拆解（舊現價日）：評價日與目標時點跟著現價日走
    PXDATE = VALDATE = DATADATE = OVR["px_date"]

BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
YEL = PatternFill("solid", fgColor="FFF2CC")
HDR = PatternFill("solid", fgColor="D9EAD3")
SNAP = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.0.json"), encoding="utf-8"))
TKV = SNAP["source"]["version"]
TKI = SNAP["items"]
tk_fresh, tk_cached, tk_dec = TKI["IF_TaskTokFresh"]["values"], TKI["IF_TaskTokCached"]["values"], TKI["IF_TaskTokDec"]["values"]
pf = {m: (TKI[f"IF_PriceFresh_{m}"]["values"], TKI[f"IF_PriceCached_{m}"]["values"], TKI[f"IF_PriceOut_{m}"]["values"]) for m in ("Luna", "Terra", "Sol")}
if not isinstance(pf["Luna"][0], (int, float)):
    pf = {m: tuple(x if isinstance(x, (int, float)) else x["基準"] for x in v) for m, v in pf.items()}

RMJ = json.load(open(os.path.join(DATA, "relmult_hist", "out", "cyberagent.json"), encoding="utf-8"))
RM_METHOD = RMJ["method_version"].split("（")[0]
RMG = RMJ["groups"]
SEGGRP = ["Media", "Game"]           # 分部劃分與同業分組（判準寫在 README「Comparable 分部 P/S 加總」）：Media&IP 與インターネット広告 → Media；ゲーム → Game
PSJ = json.load(open(os.path.join(DATA, "relmult_hist", "out", PPF), encoding="utf-8"))["companies"]["cyberagent"]
PSG_ = PSJ["groups"]
PS_ASOF = datetime.date.fromisoformat(json.load(open(os.path.join(DATA, "relmult_hist", "out", PPF), encoding="utf-8"))["as_of"])
PSNAME = {"LYCORP": "LY Corporation", "NAVER": "NAVER", "KAKAO": "Kakao", "META": "Meta Platforms", "PINS": "Pinterest", "TTD": "The Trade Desk",
          "CAPCOM": "CAPCOM", "KONAMI": "KONAMI Group", "NEXON": "NEXON", "SQUAREENIX": "SQUARE ENIX HD", "BANDAINAMCO": "BANDAI NAMCO HD", "KOEITECMO": "KOEI TECMO HD", "NINTENDO": "任天堂"}
PSCUR = {"LYCORP": "JPY", "NAVER": "KRW", "KAKAO": "KRW", "META": "USD", "PINS": "USD", "TTD": "USD",
         "CAPCOM": "JPY", "KONAMI": "JPY", "NEXON": "JPY", "SQUAREENIX": "JPY", "BANDAINAMCO": "JPY", "KOEITECMO": "JPY", "NINTENDO": "JPY"}
PSROWS = []   # (群組, 代號, 公司, P/S, 價格日, 幣別)；Media 在前、Game 在後
for _g in SEGGRP:
    _stale = {x.split("(")[0]: datetime.date.fromisoformat(x.split("(")[1].rstrip(")")) for x in PSG_[_g]["stale"]}
    for tk_ in RMG[_g]["peers"]:
        PSROWS.append((_g, tk_, PSNAME[tk_], float(PSG_[_g]["peers"][tk_]), _stale.get(tk_, PS_ASOF), PSCUR[tk_]))
PSDB = {g_: PSG_[g_]["db_last_quarter"]["median"] for g_ in SEGGRP}
PSDBN = {g_: PSG_[g_]["db_last_quarter"]["n_peers"] for g_ in SEGGRP}


def _q(v, q):
    v = sorted(v); n = len(v); pos = (n - 1) * q; lo = int(pos); fr = pos - lo
    return v[lo] + (v[min(lo + 1, n - 1)] - v[lo]) * fr


PSQ = {g_: tuple(round(_q([x[3] for x in PSROWS if x[0] == g_], q_), 3) for q_ in (0.25, 0.5, 0.75)) for g_ in SEGGRP}
RELR = {g_: (RMG[g_]["geo_base"], RMG[g_]["sens"]["low"], RMG[g_]["sens"]["high"]) for g_ in SEGGRP}

wb = openpyxl.Workbook()
wb.remove(wb.active)
S = {n: wb.create_sheet(n) for n in ["README", "In", "Q", "PL", "DCF", "Val", "Peers", "RevDCF", "Recon", "Sens", "Sources"]}

YRS = ["FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E", "FY2033E"]
C0 = 3  # 欄 C＝FY2024
CL = [L(C0 + i) for i in range(10)]  # C..L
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


# =====================================================================================
# Q 頁：事實總帳（歷史數字；PL 實績欄引用）— 必須先於 In 頁建立（In 的 Derived 列引用 Q）
# =====================================================================================
Q = S["Q"]
QR = {}


def g_(m, y, div=1000.0):
    return FX.get(m, f"FY{y}（") / div


put(Q, "A1", "Q — 歷史事實（決算短信、有價證券報告書、公司簡報；逐列來源。十億日圓＝百萬日圓 ÷ 1000；全文見 data/facts_cyberagent.csv）", BOLD)
put(Q, "A2", "分部口徑：公司 FY2025 重編後口徑（含分部間營收）；FY2024 為回推值（誤差約 ±0.05 十億日圓）；FY2026 取決算短信原檔的報告分部表（百萬日圓）。分部間消除＝合併營收減四分部合計（Derived）。", None)
for j, h in enumerate(["鍵", "指標", "單位", "FY2024A", "FY2025A", "FY2026A", "標記", "來源", "來源誘因"]):
    put(Q, f"{L(j+1)}3", h, BOLD, HDR)
_segm = "分部營收｜Media&IP"; _sega = "分部營收｜インターネット広告"; _segg = "分部營收｜ゲーム"; _segi = "分部營收｜投資育成"
_oi = {y: g_("合併營業利益", y) for y in (2024, 2025, 2026)}
_so = {"media": [g_("分部營業利益｜Media&IP", y) for y in (2024, 2025, 2026)], "ad": [g_("分部營業利益｜インターネット広告", y) for y in (2024, 2025, 2026)],
       "game": [g_("分部營業利益｜ゲーム", y) for y in (2024, 2025, 2026)]}
_oth = [_oi[y] - _so["media"][i] - _so["ad"][i] - _so["game"][i] for i, y in enumerate((2024, 2025, 2026))]
_qrows = [
    ("seg_media", "Media&IP 分部營收（含分部間）", [g_(_segm, y) for y in (2024, 2025, 2026)], "Derived", "FY2025＝有價證券報告書 p.95；FY2024＝由 YoY 回推；FY2026＝決算短信原檔報告分部表"),
    ("seg_ad", "インターネット広告 分部營收", [g_(_sega, y) for y in (2024, 2025, 2026)], "Derived", "同上"),
    ("seg_game", "ゲーム 分部營收", [g_(_segg, y) for y in (2024, 2025, 2026)], "Derived", "同上"),
    ("seg_inv", "投資育成 分部營收", [g_(_segi, y) for y in (2024, 2025, 2026)], "Derived", "FY2026＝決算短信原檔全年 358 百萬日圓；分部營業損益 −2,007 百萬日圓"),
    ("seg_adj", "分部間消除（＝合併營收 − 四分部合計）", None, "Derived", "由合併營收與四分部相減；FY2025 公司原表 −37.107（差 0.001）"),
    ("rev", "合併營收", [g_("合併營收", y) for y in (2024, 2025, 2026)], "Verified", "決算短信（irbank XBRL 轉載）與公司 IR 5-Year 頁"),
    ("cogs", "營業成本", [g_("營業成本", y) for y in (2024, 2025, 2026)], "Verified", "決算短信（irbank XBRL 轉載）"),
    ("oi", "合併營業利益", [_oi[y] for y in (2024, 2025, 2026)], "Verified", "決算短信"),
    ("soi_media", "Media&IP 分部營業利益", _so["media"], "Derived", "FY2025 有價證券報告書；FY2024 前期比較值；FY2026 決算短信原檔"),
    ("soi_ad", "インターネット広告 分部營業利益", _so["ad"], "Derived", "同上"),
    ("soi_game", "ゲーム 分部營業利益", _so["game"], "Derived", "同上"),
    ("soi_oth", "投資育成＋全社費用等（＝合併營業利益 − 三分部）", _oth, "Derived", "FY2026 決算短信：投資育成 −2.007＋全社費用等 −14.090"),
    ("pbt", "稅前利益", [g_("稅前利益", y) for y in (2024, 2025, 2026)], "Verified", "決算短信"),
    ("ptot", "當期淨利（含非控制權益）", [g_("稅前利益", y) - g_("所得稅", y) for y in (2024, 2025, 2026)], "Derived", "稅前利益 − 所得稅"),
    ("nio", "歸屬母公司淨利", [g_("歸屬母公司淨利", y) for y in (2024, 2025, 2026)], "Verified", "決算短信"),
    ("eps", "基本 EPS（日圓）", [g_("基本 EPS", y, 1.0) for y in (2024, 2025, 2026)], "Verified", "決算短信"),
    ("da", "折舊攤銷（CF 表）", [g_("折舊攤銷（CF 表）", y) for y in (2024, 2025, 2026)], "Verified", "決算短信 CF"),
    ("cxp", "有形固定資產取得支出", [g_("有形固定資產取得支出", y) for y in (2024, 2025, 2026)], "Verified", "決算短信 CF"),
    ("cxi", "無形固定資產取得支出", [g_("無形固定資產取得支出", y) for y in (2024, 2025, 2026)], "Verified", "決算短信 CF"),
    ("ocf", "營業現金流", [g_("營業現金流", y) for y in (2024, 2025, 2026)], "Verified", "決算短信 CF"),
]
r = 4
for key, lab, vals, tag, src in _qrows:
    QR[key] = r
    put(Q, f"A{r}", key); put(Q, f"B{r}", lab); put(Q, f"C{r}", "日圓" if key == "eps" else "十億日圓")
    if vals is None:
        for j in range(3):
            cl = L(4 + j)
            put(Q, f"{cl}{r}", f"={cl}{QR['rev']+0}-SUM({cl}{QR['seg_media']}:{cl}{QR['seg_inv']})" if False else None)
    else:
        for j, v in enumerate(vals):
            put(Q, f"{L(4+j)}{r}", round(v, 6), BLUE)
    put(Q, f"G{r}", tag); put(Q, f"H{r}", src + "（逐列見 data/facts_cyberagent.csv）")
    r += 1
# seg_adj 公式（rev 列在其後）
for j in range(3):
    cl = L(4 + j)
    put(Q, f"{cl}{QR['seg_adj']}", f"={cl}{QR['rev']}-SUM({cl}{QR['seg_media']}:{cl}{QR['seg_inv']})", None, None, "#,##0.000")
Q.column_dimensions["B"].width = 44; Q.column_dimensions["H"].width = 80


def QQ(key, i):  # i: 0,1,2 -> D,E,F
    return f"Q!${L(4+i)}${QR[key]}"


# =====================================================================================
# In 頁
# =====================================================================================
IN = S["In"]
INR = {}   # key -> row
IN_ROWS = []  # (key,label,unit,lo,base,hi,tag,src,note)
SEC = []


def sec(title):
    IN_ROWS.append(("#", title))


# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, label, unit, lo, base, hi, tag, src, note="", fmt=None):
    IN_ROWS.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, note, fmt), __file__, has_src2=False))


def FV(m, per, div=1000.0):
    return FX.get(m, per) / div          # 百萬日圓 → 十億日圓


SNAPSRC = "data/tokenomics_snapshot_v22.0.json（Tokenomics v22.0，import_tokenomics.py --check 通過）"
UE = "v0.2 改讀 unit_economics（該模型 v0.1 完成前於此自建）"
HPOL = "docs/plan/高不確定性預估工作原則.md"
TAN = "決算短信 2026 年 9 月期（2026-11-11）"
SEGSRC = "data/facts_cyberagent.csv 分部列（FY2025＝有價證券報告書 p.95；FY2026＝決算短信原檔）"

sec("A. 日期、現價、股數與資產負債")
inp("data_date", f"資料截止日（最新財報＝FY2026 全年，2026-11-11 發布；現價 {PXDATE.isoformat()}）", "日期", None, DATADATE, None, "Derived", "facts_cyberagent.csv 擷取日")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"software_ai/data/px/{PXF}（東證 {PXC['date']} 收盤；Yahoo Finance 日線）")
inp("rf_date", "無風險利率基準日", "日期", None, RFDATE, None, "Verified", f"software_ai/data/market_params_{PX.DATE}.json（JP）")
inp("cons_date", "共識目標價基準日（財報前，只作歷史對照）", "日期", None, datetime.date(2026, 10, 22), None, "Interested-party", "stockanalysis.com 統計頁（頁面價格日 2026-10-22，早於 2026-11-11 決算）", "來源誘因：賣方預估")
inp("val_date", "評價日", "日期", None, VALDATE, None, "Derived", "同股價基準日（資產負債表為 2026-09-30，見下）")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(E6,12)", None, "Derived", "原則第 10 節第 26 條")
inp("fye", "FY2027 會計年度結束日（9 月制）", "日期", None, FYE, None, "Verified", "公司 9 月制；FY2027＝2026-10～2027-09")
inp("px", f"現價（{PXDATE.isoformat()} 收盤）", "日圓", None, PXC["close"], None, "Verified", f"software_ai/data/px/{PXF} 代號 CYBERAGENT（{PXC['source']}）", "單一來源（Yahoo Finance 日線，未還原股利）；第二來源未取得")
inp("sh_out", "發行股數（含庫藏，決算短信封面，2026-09-30）", "百萬股", None, FV("發行股數（含庫藏）", "2026-09-30", 1e6), None, "Verified", TAN + " 封面", "")
inp("sh_tsy", "庫藏股（2026-09-30，封面）", "百萬股", None, FV("庫藏股數", "2026-09-30", 1e6), None, "Verified", TAN + " 封面", "J-ESOP 等股權交付信託：決算短信封面未列，未取得；限制股票（譲渡制限付株式）已發行 234,192 股給 1 名董事（每股 1,281 日圓），含在發行股數內", "0.000000")
inp("opt_n", "新株予約權稀釋股數（庫藏股法；FY2026 平均股價下的值）", "百萬股", 0.0, FX.get("稀釋股數增加（FY2026 平均）：新株予約權", "FY2026") / 1e6, 2.8443, "Verified", "決算短信 FY2026 每股資訊、有價證券報告書 FY2026 p.101（普通股增加數 29,153,234＝轉換公司債 26,509,622＋新株予約權 2,643,612）", "庫藏股法用 FY2026 平均股價，現值較小；高＝2025-09-30 未行使標的股數合計 2,844,300（履約價未取得，不做庫藏股法）", "0.000")
inp("cb_face", "轉換公司債（2029 年到期，歐元日圓計價）面額（2026-09-30）", "十億日圓", None, 39.95, None, "Verified", "有價證券報告書 FY2026 p.83、p.103（償還預定額）", "附取得條項（交付股數上限型）；發行總額 40,000 百萬日圓，已轉換 50", "0.00")
inp("cb_cp", "轉換公司債發行時轉換價格", "日圓", None, 1507.0, None, "Verified", "有價證券報告書 FY2025 p.100（株式の発行価格 1,507 圓）", "之後配息調整未取得；現價低於此值＝價外，視為債務")
inp("cb_book", "轉換公司債計入債務的金額＝面額（2026-09-30）", "十億日圓", None, "=@@cb_face@@", None, "Derived", "同上列面額；帳面 40.217 含未攤銷溢價，到期償還的是面額", "v0.2 用帳面 40.217")
inp("cb_conv", "轉換公司債是否視為轉換（現價 > 轉換價格＝1）", "旗標", None, "=IF(@@px@@>@@cb_cp@@,1,0)", None, "Derived", "價內才計入股數並從債務扣除（if-converted）；價外視為債務", "現價低於轉換價 1,507＝價外；Sens 另列轉換案", "0")
inp("cb_mode", "DCF 的轉換公司債處理（1＝逐情境：該情境每股價值高於轉換價就視為轉換；0＝跟隨現價旗標 cb_conv）", "旗標", None, 1, None, "Derived", "持有人在價值高於轉換價時必然轉換；software_ai/docs/plan/歷史相對倍數_PS與PSG.md 第 5 節第 9 條", "同業比較每股約 1,100 日圓，低於轉換價，照現價旗標當債務", "0")
inp("sh_dil", "評價日稀釋股數＝發行 − 庫藏 ＋ 新株予約權 ＋ 轉換公司債（價內時）", "百萬股", None, "=@@sh_out@@-@@sh_tsy@@+@@opt_n@@+@@cb_conv@@*@@cb_face@@*1000/@@cb_cp@@", None, "Derived", "DCF 與 Comparable 規格第 3 節", "股數：已公告回購 12.0 十億日圓（2026-11-12～2027-01-29）尚未執行，不入股數與現金（中性）", "#,##0.000")
inp("sh_bas", "基本流通股數＝發行 − 庫藏（轉換公司債價內時加轉換股數）；Comparable 每股的分母", "百萬股", None, "=@@sh_out@@-@@sh_tsy@@+@@cb_conv@@*@@cb_face@@*1000/@@cb_cp@@", None, "Derived", "software_ai/docs/plan/歷史相對倍數_PS與PSG.md 第 5 節第 1 條：同業與歷史 P/S 的市值都用基本流通股數", "DCF 仍用稀釋股數", "#,##0.000")
inp("cash0", "現金及預金（2026-09-30）− 已決議期末股利（含代收廣告款相關資金，未拆）", "十億日圓", None, f"={FV('現金及預金', '2026-09-30')}-{FV('期末股利總額（FY2026）', '2026-09-30')}", None, "Derived", "決算短信 BS：現金及預金 234.222；期末股利每股 20 日圓、共 10.142（2026-12-18 股東常會決議，12-21 發放；決算短信、有價證券報告書 FY2026 p.42）", "9 月底除息，現價日股價已不含這筆股利，現金要先扣；代理業務下現金含應付媒體款項的時間差，淨現金可能高估；應付帳款 100.8 十億日圓（FY2026）")
inp("debt0", "有息負債：短期＋一年內到期長期＋長期借入金＋轉換公司債面額（2026-09-30）", "十億日圓", None, f"={round(FV('短期借入金', '2026-09-30') + FV('一年內到期長期借入金', '2026-09-30') + FV('長期借入金', '2026-09-30'), 3)}+@@cb_book@@", None, "Derived", "有價證券報告書 FY2026 p.103 借入金等明細表：短期 1.815、一年內到期長期 2.110、長期 54.472；轉換公司債面額 39.950", "口徑：債務本金＋融資租賃；J-GAAP 營業租賃不計入（未來最低付款 35.1 十億日圓（2026-09-30），有價證券報告書 FY2026 p.79）；融資租賃金額未取得（有價證券報告書稱不重要）", "#,##0.000")
inp("nd0", "淨有息負債＝有息負債 − 現金及預金（負值＝淨現金）", "十億日圓", None, "=@@debt0@@-@@cash0@@", None, "Derived", "上列兩列", "對照：公司簡報淨現金 135.6 十億日圓（定義未取得，Interested-party）", "#,##0.000")
inp("nd_eff", "有效淨有息負債（轉換公司債價內時由債務扣除）", "十億日圓", None, "=@@nd0@@-@@cb_conv@@*@@cb_book@@", None, "Derived", "上列", "", "#,##0.000")
inp("nci0", "非控制權益（帳面，2026-09-30）", "十億日圓", None, FV("非控制權益（帳面）", "2026-09-30"), None, "Verified", "https://irbank.net/E05072/081220261111572869/bs", "FY2026 非控制權益淨利 11.6 十億日圓；Cygames 等子公司之少數股權（構成未取得）；只扣一次（G8）")
inp("nci_ev", "非控制權益占整個股權價值的比例（DCF 腿；＝非控制權益占稅後淨利的比例）", "比例", 0.145, "=@@nci_sh@@", 0.25, "Derived", "預測期每年的稅後淨利有 22% 分給非控制權益（FY2024／FY2025／FY2026＝21.6%／24.5%／21.2%），股權價值（含淨現金與投資證券）扣同一個比例；software_ai/docs/plan/歷史相對倍數_PS與PSG.md 第 5 節第 8 條", "子公司 Cygames 自己持有大量淨資產（2025-09-30 淨資產 2,199 億日圓，少數股東 35.5%），所以淨現金不能全算給母公司股東；只按企業價值扣的結果見 Val 頁 0.9。低＝按約 14.5 倍本益比估非控制權益淨利 11.6 十億日圓；高＝FY2025 的比例取整", "0.0%")
inp("ivs0", "投資有價證券（帳面，2026-09-30）", "十億日圓", None, FV("投資有價證券", "2026-09-30"), None, "Verified", "https://irbank.net/E05072/081220261111572869/bs", "含策略性持股與投資育成；只進 DCF 股權價值（P/S 市值已含）")
inp("ivs_pct", "投資有價證券計入股權價值的比例", "%", 0.0, 0.5, 1.0, "Assumed", "其他有價證券 31.955 已按市價列帳；有市價的關係會社株式帳面 1.910、市價 7.871（多 5.960），其餘約 11.7 無市價（有價證券報告書 FY2026 p.82）。折半為判斷：變現稅負與策略性持股", "全額計入見高案；關係會社市價差約每股 12 日圓，未計入基準", "0%")

sec("B. 營收：インターネット広告（命題模組：廣告營收 × 搜尋占比 × 分流／轉換／回收）")
inp("adg27", "廣告基礎成長：FY2027（無 AI 影響的有機成長）", "%", 0.0, 0.05, 0.08, "Assumed", "FY2024／FY2025／FY2026 分部營收年增 7.4%／6.1%／5.7%（Q 頁 Derived），逐年遞減；公司未給分部指引", "", "0.0%")
inp("adg33", "廣告基礎成長：FY2033（線性收斂）", "%", 0.0, 0.03, 0.05, "Assumed", "無證據，收斂到名目成長附近", "", "0.0%")
inp("srch_sh", "搜尋型廣告占廣告分部營收比例（受聊天介面分流影響的部分）", "%", 0.20, 0.35, 0.50, "Assumed", "未找到：公司不揭露搜尋與社群、影片等類別占比", "缺：廣告分部按媒體類別（搜尋／社群／影片）占比；取得後本列可改 Derived", "0%")
inp("div_A", "情境 A：FY2033 搜尋查詢分流到聊天介面的占比", "%", 0.05, 0.10, 0.2, "Assumed", "無證據；A＝分流小", "", "0%")
inp("div_B", "情境 B：FY2033 搜尋查詢分流占比", "%", 0.1, 0.20, 0.35, "Assumed", "無證據；基準", "", "0%")
inp("div_C", "情境 C：FY2033 搜尋查詢分流占比", "%", 0.2, 0.35, 0.5, "Assumed", "無證據；C＝聊天介面（含 ChatGPT）大量接走查詢", "", "0%")
inp("lift_A", "情境 A：FY2033 AI 優化帶動廣告主預算增幅（轉換率提升→預算上調）", "%", 0.03, 0.06, 0.09, "Assumed", "公司自揭自建 AI 代理（極、CA-GAS、自動績效 AI 等）但無量化效果（Interested-party）", "", "0.0%")
inp("lift_B", "情境 B：同上", "%", 0.005, 0.03, 0.06, "Assumed", "同上", "", "0.0%")
inp("lift_C", "情境 C：同上", "%", 0.0, 0.005, 0.03, "Assumed", "同上", "", "0.0%")
inp("cap_A", "情境 A：被分流的搜尋廣告中，由聊天介面廣告（如 ChatGPT）回收的比例", "%", 0.3, 0.50, 0.7, "Assumed", "公司已開始販售 ChatGPT 廣告（極予測TD；2026-08-07 報導，無金額）", "", "0%")
inp("cap_B", "情境 B：同上", "%", 0.1, 0.30, 0.5, "Assumed", "同上", "", "0%")
inp("cap_C", "情境 C：同上", "%", 0.0, 0.10, 0.3, "Assumed", "同上", "", "0%")

sec("C. 營收：Media&IP、ゲーム、投資育成、分部間消除")
inp("mdg27", "Media&IP 成長：FY2027", "%", 0.02, 0.06, 0.10, "Assumed", "FY2025 +15.7%、FY2026 +8.0%（Q 頁）；ABEMA 營收 FY2026 +15.4%（Interested-party）", "", "0.0%")
inp("mdg33", "Media&IP 成長：FY2033（線性收斂）", "%", 0.0, 0.03, 0.05, "Assumed", "無證據", "", "0.0%")
inp("gmg27", "ゲーム成長：FY2027（hololive Dreams 全年貢獻對既有作品衰退）", "%", -0.08, 0.08, 0.20, "Assumed", "FY2026 +28.0%；Q4 單季營收 84.0（Derived，含新作上市高峰）；公司稱命中率難預測；新作 FY2027 1 款、FY2028 2 款（Interested-party）", "區間寬：遊戲逐款命中決定；基準非 Verified", "0.0%")
inp("gmg33", "ゲーム成長：FY2033（線性收斂）", "%", -0.03, 0.01, 0.04, "Assumed", "無證據", "", "0.0%")
inp("inv_flat", "投資育成營收（每年，十億日圓）", "十億日圓", None, 0.358, None, "Derived", "FY2026 實績 0.358（決算短信原檔），持平；占合併營收 0.04%", "", "0.000")
inp("adj_pct", "分部間消除占四分部營收合計比例", "%", -0.05, -0.044, -0.035, "Derived", "FY2024／FY2025／FY2026＝-4.3%／-4.1%／-4.4%（Q 頁 Derived）", "FY2026 為 Derived（四分部合計減合併）", "0.0%")
inp("gsv_A", "情境 A：FY2033 AI 降低遊戲開發成本，占遊戲營收的營業利益增量", "%", 0.01, 0.02, 0.03, "Assumed", "未找到：遊戲開發成本占比與 AI 導入量；公司稱 CA 開發 AI 於內部使用但無量化", "只進營業利益（不改營收）", "0.0%")
inp("gsv_B", "情境 B：同上", "%", 0.0, 0.01, 0.02, "Assumed", "同上", "", "0.0%")
inp("gsv_C", "情境 C：同上", "%", 0.0, 0.0, 0.01, "Assumed", "同上", "", "0.0%")

sec("D. AI 推論成本（只讀 Tokenomics 快照；不自行估 token 價格）")
inp("ad_emp", "廣告分部員工數（FY2026 年末，公司簡報口徑）", "人", None, 2690, None, "Interested-party", FX.U_DK, "公司簡報自揭；來源誘因：管理層對市場說明；作為 AI 代理任務量的人數錨", "#,##0")
inp("ai_tpd", "每名廣告員工每工作日由 AI 代理執行的任務數（FY2033 滿速）", "任務", 10, 50, 500, "Assumed", "未找到：公司未揭露 token 量或代理任務量（無法依揭露校準，G2 第 1 條）；以人均任務數為 Assumed", "缺：任務數或 token 量揭露", "0")
inp("work_days", "年工作日", "日", None, 240, None, "Assumed", "常數", "", "0")
inp("tk_f", "每任務新輸入 token（Tokenomics 任務類別 3）", "token", tk_fresh[1], tk_fresh[2], tk_fresh[3], "Analogy", f"Tokenomics {TKV} IF_TaskTokFresh 第 3 類（低＝第 2 類、高＝第 4 類）；把廣告代理任務對應到哪一類屬 Assumed", "待 AI供應鏈 確認廣告代理任務類別", "#,##0")
inp("tk_c", "每任務快取輸入 token", "token", tk_cached[1], tk_cached[2], tk_cached[3], "Analogy", f"Tokenomics {TKV} IF_TaskTokCached 第 3 類", "", "#,##0")
inp("tk_o", "每任務輸出 token", "token", tk_dec[1], tk_dec[2], tk_dec[3], "Analogy", f"Tokenomics {TKV} IF_TaskTokDec 第 3 類", "", "#,##0")
inp("p_f", "新輸入 token 價格（US$／百萬；Terra 級向模型商購買）", "US$/M", pf["Luna"][0], pf["Terra"][0], pf["Sol"][0], "Analogy", f"Tokenomics {TKV} IF_PriceFresh_Terra；低＝Luna、高＝Sol；採用哪一級屬 Assumed", "待 AI供應鏈 登錄軟體公司採購價名稱", "0.000")
inp("p_c", "快取輸入 token 價格", "US$/M", pf["Luna"][1], pf["Terra"][1], pf["Sol"][1], "Analogy", f"Tokenomics {TKV} IF_PriceCached_*", "", "0.0000")
inp("p_o", "輸出 token 價格", "US$/M", pf["Luna"][2], pf["Terra"][2], pf["Sol"][2], "Analogy", f"Tokenomics {TKV} IF_PriceOut_*", "", "0.000")
inp("route_cheap", "路由到便宜模型（Luna 級）的 token 占比", "%", 0.0, 0.0, 0.7, "Assumed", "模型組合假設；無公司揭露", "", "0%")
inp("cpt", "每任務有效推論成本＝(1 − 路由占比)× 所選級價格 ＋ 路由占比 × Luna 價格", "US$/任務", None,
    f"=(1-@@route_cheap@@)*(@@tk_f@@*@@p_f@@+@@tk_c@@*@@p_c@@+@@tk_o@@*@@p_o@@)/1000000+@@route_cheap@@*(@@tk_f@@*{pf['Luna'][0]}+@@tk_c@@*{pf['Luna'][1]}+@@tk_o@@*{pf['Luna'][2]})/1000000",
    None, "Derived", f"Tokenomics {TKV} IF_PriceFresh_Luna／Cached_Luna／Out_Luna", "", "0.00000")
inp("fx", f"日圓兌美元（{FXC['date']} 收盤，現價日即期匯率）", "日圓/US$", 140, FXC["rate"], 170, "Verified", f"software_ai/data/px/{PXF} 列 FX_USDJPY（{FXC['source']}）", "僅換算推論成本；低／高 140／170 為判斷範圍（Assumed）", "0.00")

sec("E. 損益與現金流")
inp("om_media", "Media&IP 分部營業利益率（基準＝FY2026 實績，全期持平）", "%", 0.03, "=Q!F@@Q_soi_media@@/Q!F@@Q_seg_media@@", 0.09, "Derived", "FY2026 分部營業利益 14.804 ÷ 營收 250.045（決算短信原檔）", "G2 第 3 條：無證據時持平；低／高只放 Sens（FY2025 為 3.1%）", "0.0%")
inp("om_ad", "インターネット広告 分部營業利益率（基準＝FY2026 實績）", "%", 0.02, "=Q!F@@Q_soi_ad@@/Q!F@@Q_seg_ad@@", 0.06, "Derived", "FY2026 18.521 ÷ 487.680（決算短信原檔）；FY2024／FY2025 為 4.7%／3.8%", "AI 投資使 FY2025 下降（公司說明）", "0.0%")
inp("om_game", "ゲーム 分部營業利益率（基準＝FY2026 實績）", "%", 0.15, "=Q!F@@Q_soi_game@@/Q!F@@Q_seg_game@@", 0.25, "Derived", "FY2026 60.021 ÷ 277.365；FY2025 27.7%、FY2024 15.6%（逐款命中決定，波動大）", "", "0.0%")
inp("om_oth", "投資育成＋全社費用等 對合併營收比（基準＝FY2026 實績）", "%", -0.025, "=Q!F@@Q_soi_oth@@/Q!F@@Q_rev@@", -0.01, "Derived", "FY2026 −16.10（投資育成 −2.007＋全社費用等 −14.090）÷ 合併營收", "", "0.00%")
inp("opm_adj", "全公司營業利益率調整（百分點；基準 0＝不調整；反解用旋鈕）", "%", -0.02, 0.0, 0.02, "Assumed", "基準 0；Sens 與反解整本重算用，不是證據值", "", "0.00%")
inp("opm27", "FY2027 營業利益率相對 FY2026 實績的差（只作用於 FY2027；基準＝公司預想隱含值）", "%", -0.03, "=66/1070-Q!F@@Q_oi@@/Q!F@@Q_rev@@", 0.0, "Interested-party", TAN + "：FY2027 預想營業利益 66.0 ÷ 營收 1,070.0＝6.2%，FY2026 實績 8.0%", "v0.3 新增：公司自己的一年期預想先採用；FY2028 起回到 FY2026 分部利益率，是本模型的判斷（全期都用公司預想利益率的結果見 Sens 聯動案）。公司沒有給分部預想，也沒有說明減益原因。高＝0（不採公司預想）；低＝再低約 1.2 個百分點（Assumed）", "0.00%")
inp("m_inc", "AI 增量廣告營收流入營業利益比（邊際；代理商以毛額認列營收，邊際只是毛利率扣變動費用）", "%", 0.05, 0.10, 0.20, "Assumed", "未找到：廣告分部毛利率；分部營業利益率 3.8% 為下限參照", "缺：廣告分部毛利率", "0%")
inp("m_lost", "AI 侵蝕（損失廣告營收）流出營業利益比（邊際）", "%", 0.08, 0.13, 0.25, "Assumed", "未找到：廣告分部毛利率；損失的營收固定成本不減", "同上", "0%")
inp("cogs_pct", "營業成本占營收（不含推論成本；基準＝FY2026 實績）", "%", 0.66, "=Q!F@@Q_cogs@@/Q!F@@Q_rev@@", 0.73, "Derived", "FY2026 677.952 ÷ 970.618", "基準持平；分部組合改變時營業費用為殘差（營業利益由分部決定）", "0.0%")
inp("nonop", "營業外淨額（稅前利益 − 營業利益，含特別損益，每年）", "十億日圓", -1.0, 0.4, 2.0, "Derived", "FY2024／FY2025／FY2026＝−8.9／−5.5／−0.65（含特別損益）；僅取經常項目（營業外收益−費用）三年均值 0.44", "預測期不預估特別損益", "0.0")
inp("tax", "稅率（稅金 ÷ 稅前利益）", "%", 0.28, 0.32, 0.37, "Assumed", "FY2024／FY2025／FY2026＝34.7%／36.6%／28.8%（Q 頁 Derived）；ABEMA 轉盈使有效稅率下降，無證據可外推", "", "0%")
inp("nci_sh", "非控制權益占稅後淨利比例", "%", 0.17, 0.22, 0.27, "Derived", "FY2024／FY2025／FY2026＝21.6%／24.5%／21.2%", "", "0%")
inp("da_pct", "折舊攤銷占營收（CF 表）", "%", 0.008, 0.0127, 0.018, "Derived", "FY2024／FY2025／FY2026＝1.30%／1.04%／1.46%，三年均值", "", "0.00%")
inp("cx_pct", "資本支出占營收（有形＋無形固定資產取得支出）", "%", 0.012, 0.0298, 0.035, "Derived", "FY2024／FY2025／FY2026＝2.61%／3.18%／3.14%，三年均值；低＝只計有形固定資產（約 1.2%）", "無形取得 18.5 與折舊 14.2 不相稱，攤銷口徑未釐清（未查）；高案偏保守", "0.00%")
inp("wc_k", "營運資金增加占營收增量（負＝現金流入）", "%", -0.20, -0.07, 0.10, "Derived", "FY2022 至 FY2026 的「營運資金變動 ÷ 營收增量」：+34%／−28%／−16%／−19%／FY2026（應收＋應付）−8%，五年均值約 −7%；應付媒體款項隨營收擴大是現金流入", "G3 第 2 條：依歷史比率；高案為流入消失", "0%")
inp("sbc_pct", "股票薪酬占營收（只用於 SBC 加回對照 DCF；不進目標價）", "%", 0.0, 0.00049, 0.002, "Derived", "FY2026 股票選擇權費用 0.451（營業成本 0.006＋販管費 0.445）＋限制股票報酬 0.022＝0.473 十億日圓 ÷ 營收 970.618（有價證券報告書 FY2026 p.86、p.93）", "FY2025 為 0.534；金額小，加回對照與標準 DCF 幾乎相同", "0.000%")
inp("dps0", "每股股利 FY2027（日圓，公司預想）", "日圓", None, 22.0, None, "Interested-party", TAN + "（DOE 5% 政策下之預想）", "來源誘因：管理層指引")
inp("dps_g", "每股股利年增（FY2028 起）", "%", 0.0, 0.05, 0.10, "Assumed", "公司以 DOE 5% 為政策：股利隨淨資產增長", "", "0%")

sec("F. 折現率與估值規則")
inp("rf", f"無風險利率（日本 10 年期國債，{RFDATE.isoformat()}；同批統一值）", "%", None, RFC["value"], None, RFC["tag"], f"software_ai/data/market_params_{PX.DATE}.json（JP）：{RFC['source']}", RF_NOTE + RF_FLAG, "0.000%")
inp("beta", "β（兩來源 0.64、0.68 平均後 Blume 調整＝0.67×0.66＋0.33）", "倍", 0.6, "=0.67*AVERAGE(0.64,0.68)+0.33", 1.1, "Derived", "https://stockanalysis.com/quote/tyo/4751/statistics（0.64，頁面 2026-10-22）；https://ng.investing.com/equities/cyberagent-inc?cid=952146（0.68，頁面 2026-12-24）", "兩來源都偏低，低 β 使 DCF 偏高，高案 1.1＝同批日股樣板 LY Corp 0.9 與 NAVER 1.1 之上緣", "0.00")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%（敏感度 4–6%）", "", "0.0%")
inp("kd_sp", "公司債對日本公債利差", "%", 0.003, 0.006, 0.015, "Assumed", "未逐檔查證公司債利率；日本投資級公司債利差量級的判斷，與同批日股 LY Corporation、富士通同值", "", "0.0%")
inp("kd", "稅前負債成本＝無風險利率＋利差", "%", None, "=@@rf@@+@@kd_sp@@", None, "Derived", "上列兩項相加；v0.2.1 的 1.0% 低於同日的日本 10 年公債殖利率，不合理（WACC 要用現在的邊際借款成本，不是零息轉換公司債的票面）", "", "0.00%")
inp("g_tv", "永續成長率", "%", 0.01, 0.02, 0.03, "Assumed", "標準規格預設 3%；日本名目成長與 JGB 10 年期 2.7% 下改用 2%（偏離標準，見 README）", "", "0.0%")
RB_ = lambda g_: f"software_ai/data/relmult_hist/out/cyberagent.json groups.{g_}（方法 {RM_METHOD}；base_source：{RMG[g_]['base_source']}；有效點 P/S {RMG[g_]['valid_points']['ps']}、PSG {RMG[g_]['valid_points']['psg']}）"
GRPDESC = {"Media": "Media&IP 與インターネット広告兩分部（同業＝LY Corporation、NAVER、Kakao、Meta、Pinterest、The Trade Desk）", "Game": "ゲーム分部（同業＝日本遊戲 7 家：CAPCOM、KONAMI、NEXON、SQUARE ENIX、BANDAI NAMCO、KOEI TECMO、任天堂）"}
RELNOTE = "分部沒有自己的市值，取不到分部歷史序列：基準取『全公司歷史相對倍數』（本公司 P/S ÷ 該組同業中位，20 季／PSG 12 季中位，Derived；選擇判準見 README『Comparable 分部 P/S 加總』）；1.00（分部與同業同倍數）只作 Sens 聯動案例。低／高＝JSON sens.low／sens.high"
inp("rel_media", "Media 組相對倍數 rel_mult（Media&IP、インターネット広告；P/S 與 PSG 歷史相對讀數的幾何平均）", "倍", RELR["Media"][1], RELR["Media"][0], RELR["Media"][2], "Derived", RB_("Media"), RELNOTE + "。與 v0.1 單一 P/S 的 rel_all 同一組同業、同值", "0.000")
inp("rel_game", "Game 組相對倍數 rel_mult（ゲーム；P/S 與 PSG 歷史相對讀數的幾何平均）", "倍", RELR["Game"][1], RELR["Game"][0], RELR["Game"][2], "Derived", RB_("Game"), RELNOTE + "。兩讀數差異 %.1f%%（%s 30%%）" % (RMG["Game"]["divergence"] * 100, "超過" if RMG["Game"]["divergence_gt_30pct"] else "未超過"), "0.000")
inp("psm_media", f"Media 組同業中位 P/S（{PS_ASOF.isoformat()} 現價；Comparable 主腿）", "倍", PSQ["Media"][0], "=Peers!$C$MEDROW_MEDIA", PSQ["Media"][2], "Analogy", f"software_ai/data/relmult_hist/out/{PPF}（市值÷最新 TTM 營收；非該日者逐家標逾期，見 Peers 頁）；低／高＝同業第 1／第 3 四分位", "P/S＝市值÷TTM 營收；同業皆淨額認列的平台型，本公司廣告代理按毛額認列（見 README）", "0.00")
inp("psm_game", f"Game 組同業中位 P/S（{PS_ASOF.isoformat()} 現價；Comparable 主腿）", "倍", PSQ["Game"][0], "=Peers!$C$MEDROW_GAME", PSQ["Game"][2], "Analogy", f"同上（日本遊戲 7 家）；低／高＝同業第 1／第 3 四分位", "KONAMI 最新 TTM 營收在共用基本資料檔被標為疑誤（高於季表 Jun TTM 9.6%）；KONAMI 位在中位以上，不論取哪個 TTM 值中位數都是 NEXON，本版照共用檔", "0.00")
inp("w_dcf", "加權目標價：DCF 權重", "%", 0.3, 0.5, 0.7, "Assumed", "預設 DCF 50%＋Comparable 50%（個股模型原則第 4 節）", "", "0%")
inp("tpw_A", "情境權重 A（樂觀）", "%", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", "0%")
inp("tpw_B", "情境權重 B（基準）", "%", None, 0.50, None, "Assumed", "同上", "", "0%")
inp("tpw_C", "情境權重 C（保守）", "%", None, 0.25, None, "Assumed", "同上", "", "0%")
inp("cons_tp", "市場共識平均目標價（日圓；財報前）", "日圓", None, 1801.88, None, "Interested-party", "stockanalysis.com 統計頁：16 家賣方，頁面價格日 2026-10-22（早於 2026-11-11 決算）", "來源誘因：賣方預估；只作對照，不進模型")

NAMES_SCN = {"tpw_A", "tpw_B", "tpw_C"}

put(IN, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁，不進目標價）。標記＝Verified／Interested-party／Analogy／Assumed／Derived。本版未做先驗。", BOLD)
put(IN, "A2", "事實來源：data/facts_cyberagent.csv、data/research_cyberagent.md；推論成本只讀 data/tokenomics_snapshot_v22.0.json（Tokenomics v22.0）。金額十億日圓，EPS 與股價日圓。FY＝9 月制，FY2026＝2025-10～2026-09（已結束，為實績）。適用 " + HPOL + "。", None)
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
    put(IN, f"A{r}", key)
    put(IN, f"B{r}", label)
    put(IN, f"C{r}", unit)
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
    put(IN, f"G{r}", tag)
    put(IN, f"H{r}", src)
    put(IN, f"I{r}", note)
    r += 1
IN_LAST = r - 1
for _rw in range(4, IN_LAST + 1):
    for _col in "DEF":
        _v = IN[f"{_col}{_rw}"].value
        if isinstance(_v, str) and "@@" in _v:
            IN[f"{_col}{_rw}"].value = re.sub(r"@@(\w+)@@", lambda m_: f"E{INR[m_.group(1)]}" if not m_.group(1).startswith("Q_") else str(QR[m_.group(1)[2:]]), _v)
r += 1
put(IN, f"A{r}", "J. 情境驅動對照（三情境並排，進加權目標價；本節只引用上方各列，修改請改上方藍字）", BOLD)
r += 1
for j, h in enumerate(["鍵", "項目", "單位", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "標記", "說明"]):
    put(IN, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
SCN_ROWS = {}
for k, lab, unit, kA, kB, kC in (("scn_div", "FY2033 搜尋查詢分流到聊天介面占比", "%", "div_A", "div_B", "div_C"),
                                 ("scn_lift", "FY2033 AI 優化帶動廣告主預算增幅", "%", "lift_A", "lift_B", "lift_C"),
                                 ("scn_cap", "被分流的搜尋廣告由聊天介面廣告回收的比例", "%", "cap_A", "cap_B", "cap_C"),
                                 ("scn_gsv", "FY2033 AI 降低遊戲開發成本的營業利益增量占遊戲營收比", "%", "gsv_A", "gsv_B", "gsv_C"),
                                 ("scn_w", "情境權重", "%", "tpw_A", "tpw_B", "tpw_C")):
    SCN_ROWS[k] = r
    put(IN, f"A{r}", k)
    put(IN, f"B{r}", lab)
    put(IN, f"C{r}", unit)
    for col, kk in zip("DEF", (kA, kB, kC)):
        put(IN, f"{col}{r}", f"=E{INR[kk]}", None, None, "0.0%")
    put(IN, f"G{r}", "Derived")
    put(IN, f"H{r}", f"引用 In 頁 {kA}／{kB}／{kC}；三情境只在此四個驅動分化（見 README『情境分化依據』）")
    r += 1
IN.column_dimensions["A"].width = 14
IN.column_dimensions["B"].width = 58
IN.column_dimensions["H"].width = 60
IN.column_dimensions["I"].width = 50


def I(key, absolute=True):
    return f"In!$E${INR[key]}"

# =====================================================================================
# PL 頁
# =====================================================================================
PL = S["PL"]
put(PL, "A1", "PL — 營收分部推導與損益（十億日圓；三情境 A／B／C；FY2024A–FY2026A 實績，FY2027E–FY2033E 預測；FY＝9 月制）", BOLD)
put(PL, "A2", "命題模組（原型 A，按廣告計價）：廣告營收＝基礎 − 搜尋分流損失 ＋ 聊天介面廣告回收 ＋ AI 優化帶動的預算增幅；AI 淨效果＝營收增量 − 營收侵蝕 − 推論成本（＋遊戲開發成本節省，只進營業利益）。廣告代理以毛額認列營收，邊際只是毛利率扣變動費用。推論成本讀 Tokenomics 快照。", None)
HR = 4
put(PL, f"A{HR}", "項目", BOLD, HDR); put(PL, f"B{HR}", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{HR}", y, BOLD, HDR)
TR, RR, SR = 5, 6, 7
put(PL, f"A{TR}", "年度序號 t（FY2026＝0）"); put(PL, f"B{TR}", "序號")
put(PL, f"A{RR}", "AI 效果爬升比例 t／7（FY2033＝1）"); put(PL, f"B{RR}", "比例")
put(PL, f"A{SR}", "線性收斂比例（FY2027＝0，FY2033＝1）"); put(PL, f"B{SR}", "比例")
for j in range(10):
    put(PL, f"{CL[j]}{TR}", j - 2)
    put(PL, f"{CL[j]}{RR}", f"=MAX(0,{CL[j]}{TR})/7", None, None, "0.000")
    put(PL, f"{CL[j]}{SR}", f"=MAX(0,{CL[j]}{TR}-1)/6", None, None, "0.000")


def path(a, b, col):
    return f"({I(a)}+({I(b)}-{I(a)})*{col}${SR})"


PR = {}
BLOCK_ROWS = ["media", "ad_base", "ad_ero", "ad_cap", "ad_lift", "ad", "game", "inv", "adj", "rev", "chk_seg", "rev_noai", "ai_inc", "ai_ero", "inf", "game_sav",
              "ai_net", "ai_oi", "oi_base", "oi", "cogs", "gp", "opx", "nonop", "pbt", "tax", "ni", "nci", "nio", "eps", "om"]
LABEL = {
    "media": ("Media&IP", "十億日圓"), "ad_base": ("廣告基礎營收（無 AI 影響）", "十億日圓"), "ad_ero": ("AI 侵蝕：搜尋查詢分流到聊天介面的廣告損失", "十億日圓"),
    "ad_cap": ("AI 增量：聊天介面廣告回收（如 ChatGPT 廣告）", "十億日圓"), "ad_lift": ("AI 增量：優化帶動廣告主預算增幅", "十億日圓"),
    "ad": ("インターネット広告", "十億日圓"), "game": ("ゲーム", "十億日圓"), "inv": ("投資育成", "十億日圓"), "adj": ("セグメント間取引", "十億日圓"),
    "rev": ("合併營收", "十億日圓"), "chk_seg": ("檢查：分部合計 − 合併營收", "十億日圓"),
    "rev_noai": ("無 AI 影響的合併營收", "十億日圓"), "ai_inc": ("AI 營收增量合計", "十億日圓"), "ai_ero": ("AI 營收侵蝕合計（負值）", "十億日圓"),
    "inf": ("推論成本合計（向模型商購買）", "十億日圓"), "game_sav": ("AI 降低遊戲開發成本（只進營業利益）", "十億日圓"),
    "ai_net": ("AI 淨效果（營收：增量 − 侵蝕 − 推論成本）", "十億日圓"), "ai_oi": ("AI 淨效果（營業利益：增量×邊際 − 侵蝕×邊際 ＋ 遊戲節省 − 推論成本）", "十億日圓"),
    "oi_base": ("營業利益（無 AI 基礎：分部營收 × 分部營業利益率）", "十億日圓"), "oi": ("營業利益", "十億日圓"), "cogs": ("營業成本（含推論成本）", "十億日圓"),
    "gp": ("毛利", "十億日圓"), "opx": ("營業費用（殘差＝毛利 − 營業利益）", "十億日圓"), "nonop": ("營業外淨額（含特別損益）", "十億日圓"),
    "pbt": ("稅前利益", "十億日圓"), "tax": ("所得稅", "十億日圓"), "ni": ("稅後淨利（含非控制權益）", "十億日圓"), "nci": ("非控制權益", "十億日圓"),
    "nio": ("歸屬母公司淨利", "十億日圓"), "eps": ("EPS（預測＝稀釋；實績＝基本，日圓）", "日圓"), "om": ("營業利益率", "%"),
}
PCT = {"om"}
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
            f["media"] = f"={QQ('seg_media', qi)}"; f["ad"] = f"={QQ('seg_ad', qi)}"; f["game"] = f"={QQ('seg_game', qi)}"; f["inv"] = f"={QQ('seg_inv', qi)}"
            f["adj"] = f"={QQ('seg_adj', qi)}"; f["rev"] = f"={QQ('rev', qi)}"
            f["ad_base"] = f"={c}{R['ad']}"
            f["chk_seg"] = f"={c}{R['media']}+{c}{R['ad']}+{c}{R['game']}+{c}{R['inv']}+{c}{R['adj']}-{c}{R['rev']}"
            f["cogs"] = f"={QQ('cogs', qi)}"; f["oi"] = f"={QQ('oi', qi)}"; f["pbt"] = f"={QQ('pbt', qi)}"; f["ni"] = f"={QQ('ptot', qi)}"
            f["tax"] = f"={c}{R['pbt']}-{c}{R['ni']}"; f["nio"] = f"={QQ('nio', qi)}"; f["nci"] = f"={c}{R['ni']}-{c}{R['nio']}"; f["eps"] = f"={QQ('eps', qi)}"
            f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"; f["nonop"] = f"={c}{R['pbt']}-{c}{R['oi']}"
            f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
        else:
            rr_ = f"{c}${RR}"
            f["media"] = f"={p}{R['media']}*(1+{path('mdg27','mdg33',c)})"
            f["ad_base"] = f"={p}{R['ad_base']}*(1+{path('adg27','adg33',c)})"
            f["ad_ero"] = f"=-{c}{R['ad_base']}*{I('srch_sh')}*{scn(s,'div')}*{rr_}"
            f["ad_cap"] = f"=-{c}{R['ad_ero']}*{scn(s,'cap')}"
            f["ad_lift"] = f"={c}{R['ad_base']}*{I('srch_sh')}*(1-{scn(s,'div')}*{rr_})*{scn(s,'lift')}*{rr_}"
            f["ad"] = f"={c}{R['ad_base']}+{c}{R['ad_ero']}+{c}{R['ad_cap']}+{c}{R['ad_lift']}"
            f["game"] = f"={p}{R['game']}*(1+{path('gmg27','gmg33',c)})"
            f["inv"] = f"={I('inv_flat')}"
            f["adj"] = f"={I('adj_pct')}*({c}{R['media']}+{c}{R['ad']}+{c}{R['game']}+{c}{R['inv']})"
            f["rev"] = f"={c}{R['media']}+{c}{R['ad']}+{c}{R['game']}+{c}{R['inv']}+{c}{R['adj']}"
            f["chk_seg"] = f"={c}{R['media']}+{c}{R['ad']}+{c}{R['game']}+{c}{R['inv']}+{c}{R['adj']}-{c}{R['rev']}"
            f["rev_noai"] = f"=({c}{R['media']}+{c}{R['ad_base']}+{c}{R['game']}+{c}{R['inv']})*(1+{I('adj_pct')})"
            f["ai_inc"] = f"={c}{R['ad_cap']}+{c}{R['ad_lift']}"
            f["ai_ero"] = f"={c}{R['ad_ero']}"
            f["inf"] = f"={I('ad_emp')}*{I('ai_tpd')}*{I('work_days')}*{rr_}*{I('cpt')}*{I('fx')}/1000000000"
            f["game_sav"] = f"={c}{R['game']}*{scn(s,'gsv')}*{rr_}"
            f["ai_net"] = f"={c}{R['ai_inc']}+{c}{R['ai_ero']}-{c}{R['inf']}"
            f["ai_oi"] = f"={c}{R['ai_inc']}*{I('m_inc')}+{c}{R['ai_ero']}*{I('m_lost')}+{c}{R['game_sav']}-{c}{R['inf']}"
            f["oi_base"] = f"={c}{R['media']}*{I('om_media')}+{c}{R['ad_base']}*{I('om_ad')}+{c}{R['game']}*{I('om_game')}+{c}{R['rev_noai']}*({I('om_oth')}+{I('opm_adj')}{'+' + I('opm27') if j == 3 else ''})"   # opm27 只作用於 FY2027（公司預想）
            f["oi"] = f"={c}{R['oi_base']}+{c}{R['ai_oi']}"
            f["cogs"] = f"={I('cogs_pct')}*{c}{R['rev']}+{c}{R['inf']}"
            f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
            f["nonop"] = f"={I('nonop')}"; f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"; f["tax"] = f"={c}{R['pbt']}*{I('tax')}"
            f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"; f["nci"] = f"={c}{R['ni']}*{I('nci_sh')}"; f["nio"] = f"={c}{R['ni']}-{c}{R['nci']}"
            f["eps"] = f"={c}{R['nio']}*1000/({I('sh_dil')})"; f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
        for k, v in f.items():
            cell = put(PL, f"{c}{R[k]}", v)
            cell.number_format = "0.0%" if k in PCT else ("0.00" if k == "eps" else "#,##0.0")

row = STD0
put(PL, f"A{row}", "標準損益表（情境 B；J-GAAP 合併，十億日圓，EPS 日圓）", BOLD, HDR)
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
    ("oth", "其他收入（淨額，含特別損益）", "十億日圓", lambda c, j: f"={c}{RB['nonop']}"),
    ("pti", "稅前利益", "十億日圓", lambda c, j: f"={c}{RB['pbt']}"),
    ("tax", "所得稅", "十億日圓", lambda c, j: f"={c}{RB['tax']}"),
    ("ni", "稅後淨利（含非控制權益）", "十億日圓", lambda c, j: f"={c}{RB['ni']}"),
    ("nm", "淨利率", "%", lambda c, j: f"={c}{{ni}}/{c}{{rev}}"),
    ("eps", "EPS（預測＝稀釋；歸屬母公司，日圓；實績＝基本）", "日圓", lambda c, j: f"={c}{RB['eps']}"),
]
for k, lab, unit, fn in std_def:
    IX[k] = row; row += 1
for k, lab, unit, fn in std_def:
    rr_ = IX[k]
    put(PL, f"A{rr_}", lab); put(PL, f"B{rr_}", unit)
    for j in range(10):
        c = CL[j]; v = fn(c, j)
        if v is None: continue
        cell = put(PL, f"{c}{rr_}", v.format(**IX))
        cell.number_format = "0.0%" if unit == "%" else ("0.00" if k == "eps" else "#,##0.0")
put(PL, f"A{row}", "比率（表尾）", BOLD); row += 1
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
put(PL, f"A{row}", "標準損益表口徑：日本會計準則（J-GAAP）。預測期營業成本＝營業成本率 × 營收＋推論成本；營業費用為殘差（營業利益由「分部營收 × 分部營業利益率＋AI 淨效果」決定），營業利益以下取自上方情境 B 區塊。FY2026 稅前利益含特別利益 1.6 與特別損失 3.9 十億日圓；預測期不預估特別損益。")
row += 2
PLSUM = row
put(PL, f"A{row}", "分部對帳（三情境 × 全部年度；差額＝分部合計 − 合併營收，單位十億日圓）", BOLD); row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部合計 − 合併營收（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_seg']})" for c in CL) + ")", None, None, "0.000")
    row += 1
PL.column_dimensions["A"].width = 62

# =====================================================================================
# DCF 頁
# =====================================================================================
DC = S["DCF"]
put(DC, "A1", "DCF — 無槓桿自由現金流（FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；股票薪酬不加回）", BOLD)
put(DC, "A2", "金額十億日圓。期中折現；FY2027 只計評價日之後的剩餘期間（stub）。WACC 與稅率見 Val 頁。營運資金僅以營收增量比率估計（廣告代理的應付媒體款項隨營收擴大＝現金流入）。", None)
put(DC, "A4", "項目", BOLD, HDR); put(DC, "B4", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(DC, f"{CL[j]}4", y, BOLD, HDR)
put(DC, "A5", "期間占比（FY2027＝評價日至 9/30 的比例）")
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
    put(DC, f"A{row}", f"情境 {s}", BOLD, HDR); row += 1
    rows = {}
    for k, lab in (("oi", "營業利益（EBIT）"), ("nopat", "NOPAT＝EBIT ×（1 − 稅率）"), ("da", "＋折舊攤銷"), ("cx", "− 資本支出"), ("wc", "− 營運資金增加"), ("fcff", "FCFF"), ("pv", "FCFF 現值（含 stub 占比）"),
                   ("int", "稅後淨利息（有息負債 × 稅前負債成本 ×（1 − 稅率））"), ("div", "股利（每股股利 × 股數）"), ("gate", "現金收支：FCFF − 稅後利息 − 股利")):
        rows[k] = row; put(DC, f"A{row}", lab); row += 1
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
    put(DC, f"A{row}", f"情境 {s_}：FCFF（股票薪酬加回）"); put(DC, f"A{row + 1}", f"情境 {s_}：現值（含 stub 占比）")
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
put(V, "A2", "DCF 為標準 FCFF 版（個股DCF標準規格 v1.0）；Comparable 主腿＝Σ 分部（該組同業中位 P/S × 該組 rel_mult × 目標時點 TTM 分部營收；目標日往回 12 個月，依日數加權 FY2027 與 FY2028），投資育成與分部間消除按三個營運分部的營收加權平均倍數估，不再扣非控制權益（P/S 的市值只含母公司股東的部分，v0.3），每股除以基本流通股數；分部與同業分組判準見 README。本版不含 EV／EBITDA 分部加總對照列：未取得同業 EBITDA 與公司最近四季分部 EBITDA 率（見 README）。五級評等：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空；先看收支關卡。", None)
r = 4
put(V, f"A{r}", "0.3 結論", BOLD); r += 1
for j, h in enumerate(["項目", "數值", "對照", "對照", "說明"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k in ("tpdcf", "tpcomp", "tp", "px", "cons", "up", "upc", "tier", "valrate", "gate_chk", "gate_in", "rec", "conf"):
    VR[k] = r; r += 1
r += 1
put(V, f"A{r}", "0.2 折現率", BOLD); r += 1
for k, lab in (("rf", f"無風險利率（日本 10 年期，{RFDATE.isoformat()}）"), ("beta", "β"), ("erp", "股權風險溢酬"), ("ke", "股權成本 ke"), ("kd", "稅前負債成本"), ("kdat", "稅後負債成本"),
               ("emkt", "股權市值（十億日圓）"), ("dmkt", "有息負債（十億日圓）"), ("we", "股權權重"), ("wacc", "WACC"), ("ronic", "RONIC（＝WACC，新投資價值中性）"), ("g", "永續成長率")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.1 DCF 彙總（三情境）", BOLD); r += 1
VR["dh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("ev0", "判斷用：轉換公司債當債務時的企業價值"), ("cbps", "判斷用：轉換公司債當債務時的每股價值（日圓，評價日）"), ("cbflag", "轉換公司債是否轉換（1＝轉換：不扣債、加股數、從債務權重移到股權權重）"), ("waccs", "本情境 WACC（轉換時的轉換公司債算股權）"), ("pvx", "明確期 FCFF 現值（含 stub；本情境 WACC）"), ("nop33", "FY2033 NOPAT＝FY2033 NOPAT ×（1 + g）"), ("tv", "永續價值＝NOPAT(FY2034)×(1 − g／RONIC)／(WACC − g)"),
               ("pvtv", "永續價值現值"), ("ev", "企業價值 EV"), ("tvsh", "永續價值占 EV"), ("nd", "− 淨有息負債（負值＝淨現金；該情境轉換時不含轉換公司債）"), ("nci", "− 非控制權益（企業價值＋淨現金＋投資證券，再 × 占比）"),
               ("ivs", "＋ 投資有價證券（帳面 × 計入比例）"), ("shd", "每股除數（百萬股，稀釋；轉換時加轉換股數）"), ("eqv", "股權價值"), ("shv", "每股價值（日圓，評價日）"), ("dcf12", "DCF 情境價值推到 12 個月後（× (1+ke) − 股利）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.1a 終值折現年數核對（G14 第 3 條：永續價值視為最後一個預測年度年底的價值）", BOLD); r += 1
for k, lab in (("tvyr_m", "終值折現年數（模型）＝FY2033 期中折現年數 ＋ 0.5"), ("tvyr_c", "評價日到 FY2033 年度年底（EDATE(FY2027 年底, 72)）的年數（日曆日 ÷ 365）"),
               ("tvyr_d", "差（年）：模型 − 日曆（只因 2028、2032 兩個閏日；模型用整年加 stub 的 365 日慣例，與 tools/fcff_dcf.py 同；未修改）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.0 Comparable 主腿（G6，v0.2 改分部 P/S 加總）：Σ（該組同業中位 P/S × 該組 rel_mult × 目標時點 TTM 分部營收），P/S 為母公司市值口徑，不再扣淨債務與非控制權益，÷ 基本流通股數", BOLD); r += 1
VR["pm_h"] = r
for j_, h_ in enumerate(["分部", "情境 A", "情境 B", "情境 C", "同業中位 P/S × rel_mult（該組）", "rel_mult（該組）"]):
    put(V, f"{L(j_+1)}{r}", h_, BOLD, HDR)
r += 1
for k_, lab_ in (("pm_media", "Media&IP（目標時點 TTM 營收，十億日圓）"), ("pm_ad", "インターネット広告（TTM 營收）"), ("pm_game", "ゲーム（TTM 營收）"), ("pm_inv", "投資育成（TTM 營收）"),
                 ("pm_adj", "セグメント間取引（TTM 營收）"), ("pm_rev", "合併 TTM 營收（目標時點）"),
                 ("pm_vm", "Media&IP 價值＝TTM 營收 × Media 組倍數（十億日圓）"), ("pm_va", "インターネット広告 價值＝TTM 營收 × Media 組倍數"), ("pm_vg", "ゲーム 價值＝TTM 營收 × Game 組倍數"),
                 ("pm_vo", "投資育成與分部間消除 價值＝其 TTM 營收 × 三營運分部營收加權平均倍數（欄 E 為該加權倍數）"), ("pm_ev", "分部 P/S 加總（股權口徑市值）"),
                 ("pm_nd", "淨有息負債（P/S 為市值口徑，已含負債，不再扣）"), ("pm_nci", "非控制權益（P/S 市值只含母公司股東，不再扣；仍扣帳面的結果見 0.9）"), ("pm_eq", "股權價值"), ("pm_ps", "每股價值（日圓，目標時點；Comparable 主腿）")):
    VR[k_] = r; put(V, f"A{r}", lab_); r += 1
r += 1
put(V, f"A{r}", "0.0b 對照：v0.1『全公司單一 P/S』讀數（Media 組同業中位 P/S × Media 組 rel_mult × 合併 TTM 營收；不進加權）", BOLD); r += 1
for k_, lab_ in (("s1_ev", "單一 P/S 加總（股權口徑市值，十億日圓）"), ("s1_ps", "每股價值（日圓，目標時點）"), ("s1_tp", "單一 P/S 讀數的 Comparable 目標價（情境加權）"), ("s1_w", "單一 P/S 讀數下的加權目標價（DCF 權重不變）"), ("s1_up", "單一 P/S 讀數下加權目標價的上檔空間"), ("s1_d", "分部 P/S 加總 − 單一 P/S：Comparable 目標價差（日圓）")):
    VR[k_] = r; put(V, f"A{r}", lab_); r += 1
r += 1
put(V, f"A{r}", "情境目標價", BOLD); r += 1
for k, lab in (("t_A", "情境 A 目標價"), ("t_B", "情境 B 目標價"), ("t_C", "情境 C 目標價"), ("wsum", "情境權重合計"), ("per", "加權目標價隱含 FY2027E 本益比（歸屬母公司 EPS；分母＝情境 B 模型）"),
               ("fcf_gate", "收支關卡（基準情境 B：FY2027–FY2031 FCFF − 稅後利息 − 股利 合計，十億日圓）"), ("gate_A", "情境 A 現金收支合計（FY2027–FY2031，十億日圓）"), ("gate_C", "情境 C 現金收支合計（FY2027–FY2031，十億日圓）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["ai_B"] = r; put(V, f"A{r}", "AI 淨效果（營業利益）FY2033E：A／B／C（十億日圓）"); r += 1
VR["ai_tp"] = r; r += 2
put(V, f"A{r}", "0.4 DCF 與 Comparable 落差分解（情境 B，每股日圓；兩法皆在目標時點）", BOLD); r += 1
for k, lab in (("g_tot", "落差＝Comparable 每股 − DCF 每股"), ("g_mult", "其中：倍數（P/S 主腿加總 ÷ 基本股數 − DCF 隱含目標時點 EV ÷ 稀釋股數）"),
               ("g_lev", "其中：槓桿（P/S 主腿為母公司市值口徑，不調整；DCF 由 EV 調整淨債務、非控制權益與投資證券）"), ("g_time", "其中：時點（兩法同在目標時點）"),
               ("g_sbc", "其中：股票薪酬（DCF 不加回，兩法都當成本）"), ("g_chk", "檢查：分解合計 − 落差（應為零）"),
               ("g_evd", "DCF 隱含目標時點 EV（十億日圓）"), ("g_imp", "DCF 隱含股權價值／目標時點 TTM 合併營收（P/S，倍）"), ("g_sum", "P/S 主腿使用的加權 P/S（倍，含 rel_mult）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.5 本公司現行倍數與同業（第 47 條）", BOLD); r += 1
for k, lab in (("c_ps", "本公司現行 P/S（現價 × 基本流通股數 ÷ FY2026 合併營收）"), ("c_psp", "同業中位 P/S 依三營運分部營收加權（情境 B 目標時點 TTM；Peers 頁；未乘 rel_mult）"), ("c_ratio", "本公司現行 P/S ÷ 加權同業中位 P/S"),
               ("c_rel", "歷史相對倍數 rel_mult 的加權平均（＝加權倍數 ÷ 加權同業中位 P/S）"), ("c_rr", "隱含重估（主腿採用 P/S ÷ 現行 P/S − 1）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.7 合理性關卡（G3 第 3 條；任一觸發須先診斷再發布）", BOLD); r += 1
for k, lab in (("z_dcf", "DCF 目標價 ÷ 現價（< 0.25 或 > 4 觸發）"), ("z_ev", "三情境 EV 最小值（< 0 觸發，十億日圓）"), ("z_rec", "投資建議為強力放空或強力買進（觸發）"),
               ("z_rev", "FY2027E 模型營收 ÷ 公司指引 − 1（絕對值 > 10% 觸發）"), ("z_ebt", "FY2027E 模型營業利益 ÷ 公司指引 − 1（絕對值 > 10% 觸發）"), ("z_any", "是否有任一觸發")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.8 DCF（股票薪酬加回）對照讀數（G5 第 3 條；只作對照，不進加權目標價）", BOLD); r += 1
for k, lab in (("sb_pvx", "明確期 FCFF 現值（SBC 加回）"), ("sb_ev", "企業價值 EV（SBC 加回）"), ("sb_shv", "每股價值（日圓，評價日；SBC 加回）"), ("sb_d12", "推到 12 個月後（× (1+ke) − 股利）"),
               ("sb_tpd", "DCF 目標價（SBC 加回；三情境加權）"), ("sb_tp", "加權目標價（若用 SBC 加回的 DCF；對照）"), ("sb_dif", "SBC 加回 DCF 目標價 − 標準 DCF 目標價（日圓）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.6 逾期核對（第 15 條；與現價基準日相差超過 2 個交易日標逾期）", BOLD); r += 1
for k, lab in (("o_rf", "無風險利率基準日"), ("o_peer", "同業倍數資料日（最舊）"), ("o_cons", "共識目標價基準日")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1

r += 1
put(V, f"A{r}", "0.9 做法換掉時的結果（不進目標價；評等由公式算）", BOLD); r += 1
for j_, h_ in enumerate(["做法", "加權目標價", "上檔空間", "評等", "DCF 目標價", "Comparable 目標價"]):
    put(V, f"{L(j_+1)}{r}", h_, BOLD, HDR)
r += 1
for k, lab in (("x_new", "本版：DCF 按整個股權價值的比例扣非控制權益，Comparable 不扣"), ("x_cmp", "Comparable 仍扣非控制權益帳面（舊做法）"), ("x_dcf", "DCF 仍只扣帳面 1.5 倍（舊做法）"), ("x_old", "兩條腿都用舊做法"),
               ("x_eq", "非控制權益只按企業價值扣（淨現金全算母公司股東的；前次口徑）"), ("x_pe", "非控制權益改用公司自己的本益比估（FY2026 淨利 × 現價本益比；和 DCF 給全公司的倍數口徑不一致，只作參考）"),
               ("x_dts", "廣告分部直接用電通現行 P/S（不乘相對倍數）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["x_gm"] = r; put(V, f"A{r}", "遊戲營收 FY2033E 對 FY2026 的累計增幅（情境 B）"); r += 1
VR["x_dps"] = r; put(V, f"A{r}", "電通現行 P/S（Peers 頁）"); r += 1

put(V, f"B{VR['tvyr_m']}", f"=DCF!{CL[9]}6+0.5", None, None, "0.0000")
put(V, f"B{VR['tvyr_c']}", f"=(EDATE({I('fye')},72)-{I('val_date')})/365", None, None, "0.0000")
put(V, f"B{VR['tvyr_d']}", f"=B{VR['tvyr_m']}-B{VR['tvyr_c']}", None, None, "0.0000")
put(V, f"B{VR['rf']}", f"={I('rf')}", None, None, "0.00%")
put(V, f"B{VR['beta']}", f"={I('beta')}", None, None, "0.00")
put(V, f"B{VR['erp']}", f"={I('erp')}", None, None, "0.0%")
put(V, f"B{VR['ke']}", f"=B{VR['rf']}+B{VR['beta']}*B{VR['erp']}", None, None, "0.00%")
put(V, f"B{VR['kd']}", f"={I('kd')}", None, None, "0.00%")
put(V, f"B{VR['kdat']}", f"=B{VR['kd']}*(1-{I('tax')})", None, None, "0.00%")
put(V, f"B{VR['emkt']}", f"={I('px')}*{I('sh_dil')}/1000", None, None, "#,##0")
put(V, f"B{VR['dmkt']}", f"={I('debt0')}-{I('cb_conv')}*{I('cb_book')}", None, None, "#,##0")
put(V, f"B{VR['we']}", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})", None, None, "0.0%")
put(V, f"B{VR['wacc']}", f"=B{VR['we']}*B{VR['ke']}+(1-B{VR['we']})*B{VR['kdat']}", None, None, "0.00%")
put(V, f"B{VR['ronic']}", f"=B{VR['wacc']}", None, None, "0.00%")
put(V, f"B{VR['g']}", f"={I('g_tv')}", None, None, "0.0%")
for j in range(3, 10):
    DC[f"{CL[j]}7"].value = DC[f"{CL[j]}7"].value.replace("WACCROW", str(VR["wacc"]))

SC = {"A": "B", "B": "C", "C": "D"}
sh = I('sh_dil')
shb = I('sh_bas')   # Comparable 每股的分母（規格第 5 節第 1 條）
for s in "ABC":
    c = SC[s]; D_ = DR[s]; R = PR[s]
    _w = f"{c}{VR['waccs']}"; L9 = CL[9]
    put(V, f"{c}{VR['nop33']}", f"=DCF!{L9}{D_['nopat']}*(1+$B${VR['g']})", None, None, "#,##0.0")
    # 轉換公司債逐情境判斷（規格第 5 節第 9 條）：先當債務算每股價值，高於轉換價就視為轉換；轉換後它是股權，資本權重同步移過去
    put(V, f"{c}{VR['ev0']}", f"=SUM(DCF!{CL[3]}{D_['pv']}:{L9}{D_['pv']})+{c}{VR['nop33']}*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})*DCF!{L9}7*(1+$B${VR['wacc']})^(-0.5)", None, None, "#,##0.0")
    put(V, f"{c}{VR['cbps']}", f"=({c}{VR['ev0']}-{I('nd0')}+{c}{VR['ivs']})*(1-{I('nci_ev')})*1000/({I('sh_out')}-{I('sh_tsy')}+{I('opt_n')})", None, None, "#,##0.00")
    put(V, f"{c}{VR['cbflag']}", f"=IF({I('cb_mode')}=1,IF({c}{VR['cbps']}>{I('cb_cp')},1,0),{I('cb_conv')})", None, None, "0")
    put(V, f"{c}{VR['shd']}", f"={I('sh_out')}-{I('sh_tsy')}+{I('opt_n')}+{c}{VR['cbflag']}*{I('cb_face')}*1000/{I('cb_cp')}", None, None, "#,##0.0")
    _e = f"({I('px')}*{c}{VR['shd']}/1000)"; _d = f"({I('debt0')}-{I('cb_book')})"
    put(V, _w, f"=IF({c}{VR['cbflag']}=1,({_e}*$B${VR['ke']}+{_d}*$B${VR['kdat']})/({_e}+{_d}),$B${VR['wacc']})", None, None, "0.00%")
    put(V, f"{c}{VR['pvx']}", "=" + "+".join(f"DCF!{CL[j_]}{D_['pv']}/DCF!{CL[j_]}7/(1+{_w})^DCF!{CL[j_]}6" for j_ in range(3, 10)), None, None, "#,##0.0")
    put(V, f"{c}{VR['tv']}", f"={c}{VR['nop33']}*(1-$B${VR['g']}/{_w})/({_w}-$B${VR['g']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['pvtv']}", f"={c}{VR['tv']}/(1+{_w})^(DCF!{L9}6+0.5)", None, None, "#,##0.0")
    put(V, f"{c}{VR['ev']}", f"={c}{VR['pvx']}+{c}{VR['pvtv']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['tvsh']}", f"={c}{VR['pvtv']}/{c}{VR['ev']}", None, None, "0.0%")
    put(V, f"{c}{VR['nd']}", f"=-({I('nd0')}-{c}{VR['cbflag']}*{I('cb_book')})", None, None, "#,##0.0")
    # 非控制權益按獲利占比扣整個股權價值（含淨現金與投資證券；規格第 5 節第 8 條）
    put(V, f"{c}{VR['nci']}", f"=-({c}{VR['ev']}+{c}{VR['nd']}+{c}{VR['ivs']})*{I('nci_ev')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ivs']}", f"={I('ivs0')}*{I('ivs_pct')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['eqv']}", f"={c}{VR['ev']}+{c}{VR['nd']}+{c}{VR['nci']}+{c}{VR['ivs']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['shv']}", f"={c}{VR['eqv']}*1000/{c}{VR['shd']}", None, None, "#,##0.00")
    put(V, f"{c}{VR['dcf12']}", f"={c}{VR['shv']}*(1+$B${VR['ke']})^(({I('tp_date')}-{I('val_date')})/365)-{I('dps0')}*(({I('tp_date')}-{I('val_date')})/365)", None, None, "#,##0.00")
    for k_, seg_ in (("pm_media", "media"), ("pm_ad", "ad"), ("pm_game", "game"), ("pm_inv", "inv"), ("pm_adj", "adj")):
        put(V, f"{c}{VR[k_]}", f"=PL!{CL[3]}{R[seg_]}*(1-({I('tp_date')}-{I('fye')})/365)+PL!{CL[4]}{R[seg_]}*({I('tp_date')}-{I('fye')})/365", None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_rev']}", f"=SUM({c}{VR['pm_media']}:{c}{VR['pm_adj']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_vm']}", f"={c}{VR['pm_media']}*$E${VR['pm_media']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_va']}", f"={c}{VR['pm_ad']}*$E${VR['pm_ad']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_vg']}", f"={c}{VR['pm_game']}*$E${VR['pm_game']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_vo']}", f"=({c}{VR['pm_inv']}+{c}{VR['pm_adj']})*({c}{VR['pm_vm']}+{c}{VR['pm_va']}+{c}{VR['pm_vg']})/({c}{VR['pm_media']}+{c}{VR['pm_ad']}+{c}{VR['pm_game']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_ev']}", f"=SUM({c}{VR['pm_vm']}:{c}{VR['pm_vo']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_nd']}", 0, None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_nci']}", 0, None, None, "#,##0.0")   # v0.3：同業與歷史 P/S 的市值都不含少數股東的部分，乘出來已是母公司市值，再扣就是扣兩次（規格第 5 節第 2 條）
    put(V, f"{c}{VR['pm_eq']}", f"={c}{VR['pm_ev']}+{c}{VR['pm_nd']}+{c}{VR['pm_nci']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['pm_ps']}", f"={c}{VR['pm_eq']}*1000/{shb}", None, None, "#,##0.00")
    put(V, f"B{VR['t_' + s]}", f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['pm_ps']}", None, None, "#,##0.00")
    put(V, f"B{VR['gate_' + s] if s != 'B' else VR['fcf_gate']}", f"=SUM(DCF!{CL[3]}{D_['gate']}:{CL[7]}{D_['gate']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_B']}", f"=PL!{CL[9]}{R['ai_oi']}", None, None, "#,##0.0")
for k_, g_ in (("pm_media", "media"), ("pm_ad", "media"), ("pm_game", "game")):
    put(V, f"E{VR[k_]}", f"={I('psm_' + g_)}*{I('rel_' + g_)}", None, None, "0.000")
    put(V, f"F{VR[k_]}", f"={I('rel_' + g_)}", None, None, "0.000")
put(V, f"E{VR['pm_vo']}", f"=C{VR['pm_vo']}/(C{VR['pm_inv']}+C{VR['pm_adj']})", None, None, "0.000")
put(V, f"B{VR['wsum']}", f"={I('tpw_A')}+{I('tpw_B')}+{I('tpw_C')}", None, None, "0%")
put(V, f"B{VR['per']}", f"=B{VR['tp']}/PL!{CL[3]}{PR['B']['eps']}", None, None, "0.0")
put(V, f"B{VR['tpdcf']}", f"={I('tpw_A')}*B{VR['dcf12']}+{I('tpw_B')}*C{VR['dcf12']}+{I('tpw_C')}*D{VR['dcf12']}", None, None, "#,##0.00")
for c_ in "BCD":
    put(V, f"{c_}{VR['s1_ev']}", f"={c_}{VR['pm_rev']}*{I('psm_media')}*{I('rel_media')}", None, None, "#,##0.0")
    put(V, f"{c_}{VR['s1_ps']}", f"=({c_}{VR['s1_ev']}+{c_}{VR['pm_nd']}+{c_}{VR['pm_nci']})*1000/{shb}", None, None, "#,##0.00")
put(V, f"B{VR['s1_tp']}", f"={I('tpw_A')}*B{VR['s1_ps']}+{I('tpw_B')}*C{VR['s1_ps']}+{I('tpw_C')}*D{VR['s1_ps']}", None, None, "#,##0.00")
put(V, f"B{VR['s1_w']}", f"={I('w_dcf')}*B{VR['tpdcf']}+(1-{I('w_dcf')})*B{VR['s1_tp']}", None, None, "#,##0.00")
put(V, f"B{VR['s1_up']}", f"=B{VR['s1_w']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['s1_d']}", f"=B{VR['tpcomp']}-B{VR['s1_tp']}", None, None, "#,##0.00")
put(V, f"B{VR['tpcomp']}", f"={I('tpw_A')}*B{VR['pm_ps']}+{I('tpw_B')}*C{VR['pm_ps']}+{I('tpw_C')}*D{VR['pm_ps']}", None, None, "#,##0.00")
put(V, f"B{VR['tp']}", f"={I('w_dcf')}*B{VR['tpdcf']}+(1-{I('w_dcf')})*B{VR['tpcomp']}", None, None, "#,##0.00")
put(V, f"B{VR['px']}", f"={I('px')}", None, None, "#,##0.00")
put(V, f"B{VR['cons']}", f"={I('cons_tp')}", None, None, "#,##0")
put(V, f"B{VR['up']}", f"=B{VR['tp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['upc']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['tier']}", f'=IF(B{VR["up"]}>0.5,"> +50%",IF(B{VR["up"]}>0.25,"+25% 至 +50%",IF(B{VR["up"]}>=-0.25,"−25% 至 +25%",IF(B{VR["up"]}>=-0.5,"−50% 至 −25%","< −50%"))))')
put(V, f"B{VR['valrate']}", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))')
put(V, f"B{VR['gate_in']}", f"=B{VR['fcf_gate']}", None, None, "#,##0.0")
put(V, f"B{VR['gate_chk']}", f'=IF(B{VR["fcf_gate"]}>=0,"通過（FY2027–FY2031 自由現金流扣利息與股利合計為正）","不通過（資金缺口，不得買進）")')
_lvl = lambda x: f"(({x}>0.5)+({x}>0.25)+({x}>=-0.25)+({x}>=-0.5))"     # 評等級數：強力買進 4 … 強力放空 0
GAPLV = f"ABS({_lvl('(Val!B%d/Val!B%d-1)' % (VR['tpdcf'], VR['px']))}-{_lvl('Val!B%d' % VR['upc'])})"
CONFT = f'IF({GAPLV}>=2,"低信度：","")&"兩法讀數"&IF({GAPLV}=0,"同級","差 "&{GAPLV}&" 級")'
put(V, f"B{VR['conf']}", "=" + CONFT)
put(V, f"B{VR['rec']}", f'=IF(AND(B{VR["gate_in"]}<0,OR(B{VR["valrate"]}="強力買進",B{VR["valrate"]}="買進")),"收支不足",B{VR["valrate"]})')
put(V, f"B{VR['g_tot']}", f"=C{VR['pm_ps']}-C{VR['dcf12']}", None, None, "#,##0.00")
put(V, f"B{VR['g_evd']}", f"=C{VR['dcf12']}*C{VR['shd']}/1000-C{VR['nd']}-C{VR['nci']}-C{VR['ivs']}", None, None, "#,##0")
put(V, f"B{VR['g_mult']}", f"=C{VR['pm_ev']}*1000/{shb}-B{VR['g_evd']}*1000/C{VR['shd']}", None, None, "#,##0.00")
put(V, f"B{VR['g_lev']}", f"=(C{VR['pm_nd']}+C{VR['pm_nci']})*1000/{shb}-(C{VR['nd']}+C{VR['nci']}+C{VR['ivs']})*1000/C{VR['shd']}", None, None, "#,##0.00")
put(V, f"B{VR['g_time']}", 0, None, None, "#,##0.00")
put(V, f"B{VR['g_sbc']}", 0, None, None, "#,##0.00")
put(V, f"B{VR['g_chk']}", f"=B{VR['g_mult']}+B{VR['g_lev']}+B{VR['g_time']}-B{VR['g_tot']}", None, None, "#,##0.000")
put(V, f"B{VR['g_imp']}", f"=(B{VR['g_evd']}+C{VR['nd']}+C{VR['nci']}+C{VR['ivs']})/C{VR['pm_rev']}", None, None, "0.00")
put(V, f"B{VR['g_sum']}", f"=C{VR['pm_ev']}/C{VR['pm_rev']}", None, None, "0.000")
put(V, f"B{VR['c_ps']}", f"={I('px')}*{shb}/1000/PL!{CL[2]}{PR['B']['rev']}", None, None, "0.00")
put(V, f"B{VR['c_psp']}", f"=((C{VR['pm_media']}+C{VR['pm_ad']})*{I('psm_media')}+C{VR['pm_game']}*{I('psm_game')})/(C{VR['pm_media']}+C{VR['pm_ad']}+C{VR['pm_game']})", None, None, "0.00")
put(V, f"B{VR['c_ratio']}", f"=B{VR['c_ps']}/B{VR['c_psp']}", None, None, "0.00")
put(V, f"B{VR['c_rel']}", f"=E{VR['pm_vo']}/B{VR['c_psp']}", None, None, "0.000")
put(V, f"B{VR['c_rr']}", f"=B{VR['g_sum']}/B{VR['c_ps']}-1", None, None, "0.0%")
for k, dref in (("o_rf", I('rf_date')), ("o_cons", I('cons_date'))):
    put(V, f"B{VR[k]}", f"={dref}", None, None, "yyyy-mm-dd")
    put(V, f"C{VR[k]}", f'=IF(NETWORKDAYS(B{VR[k]},{I("px_date")})-1>2,"逾期","正常")')
put(V, f"B{VR['o_peer']}", f"=MIN(Peers!$D$4:$D${3+len(PSROWS)})", None, None, "yyyy-mm-dd")
put(V, f"C{VR['o_peer']}", f'=COUNTIF(Peers!$E$4:$E${3+len(PSROWS)},"逾期")&" 列逾期（共 {len(PSROWS)} 列）；最舊資料日見 B"')
RT5 = lambda x: f'IF({x}>0.5,"強力買進",IF({x}>0.25,"買進",IF({x}>=-0.25,"中立",IF({x}>=-0.5,"放空","強力放空"))))'
for k, lab, note in (("tpdcf", "DCF 目標價（情境加權）", "三情境 DCF 推到 12 個月後（扣期間股利）依權重 25／50／25 加權"),
                     ("tpcomp", "Comparable 目標價（分部 P/S 加總，情境加權）", f"各分部：該組同業中位 P/S（{PS_ASOF.isoformat()} 現價，Analogy）× 該組 rel_mult（全公司歷史相對倍數，Derived）× 目標時點 TTM 分部營收，不再扣非控制權益；v0.1 單一 P/S 讀數見 0.0b"),
                     ("tp", "目標價（DCF 與 Comparable 加權）", "DCF 與 Comparable 依 In 頁權重加權"),
                     ("px", f"現價（{PXDATE.isoformat()} 收盤）", "Yahoo Finance 日線（software_ai/data/px）；單一來源，第二來源未取得"),
                     ("cons", "市場共識目標價", "stockanalysis.com，16 家，頁面價格日 2026-10-22，早於 FY2026 決算（2026-11-11）；只作對照"),
                     ("up", "上檔空間：加權目標價", ""), ("upc", "上檔空間：Comparable 目標價", ""), ("tier", "上檔空間級距", "五級固定規則；> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空"),
                     ("valrate", "估值評等（依加權目標價上檔空間，不含收支關卡）", "五級之一"),
                     ("gate_in", "入不敷出判定用：基準情境 B 收支關卡合計（十億日圓）", "供 check_rating_gate 核對；負值時買進以上改判收支不足"),
                     ("gate_chk", "收支關卡判定", "先看收支再看估值（個股模型原則第 10 節第 63 條）"), ("rec", "投資建議", "估值評等；收支關卡不通過且評等為買進以上時改為收支不足"),
                     ("conf", "評等信度", f'="DCF 讀數在"&{RT5("(B%d/B%d-1)" % (VR["tpdcf"], VR["px"]))}&"區、Comparable 讀數（分部 P/S 加總）在"&{RT5("B%d" % VR["upc"])}&"區，"&B{VR["valrate"]}&"是兩者平均；原因與成立條件見 README 頁重點觀察 5"')):
    put(V, f"A{VR[k]}", lab)
    put(V, f"E{VR[k]}", note)
put(V, f"A{VR['ai_tp']}", "AI 淨效果 FY2033E 營業利益：情境 A − 情境 C（十億日圓）")
put(V, f"B{VR['ai_tp']}", f"=B{VR['ai_B']}-D{VR['ai_B']}", None, None, "#,##0.0")
V.column_dimensions["A"].width = 64; V.column_dimensions["E"].width = 70

# 0.9 做法換掉時的結果
_grw = f"*(1+B{VR['ke']})^(({I('tp_date')}-{I('val_date')})/365)"
_W = lambda f_: "((" + "+".join(f"{I('tpw_' + s_)}*({f_(SC[s_])})*1000/{SC[s_]}{VR['shd']}" for s_ in "ABC") + ")" + _grw + ")"   # 情境加權、換成目標時點每股（各情境用自己的股數）
_ncid = _W(lambda c_: f"-{c_}{VR['nci']}-1.5*{I('nci0')}")   # 舊做法：只扣帳面 × 1.5
_ncie = _W(lambda c_: f"({c_}{VR['nd']}+{c_}{VR['ivs']})*{I('nci_ev')}")   # 前次口徑：只按企業價值扣，淨現金與投資證券全歸母公司股東
_ncip = _W(lambda c_: f"-{c_}{VR['nci']}-PL!{CL[2]}{PR['B']['nci']}*B{VR['px']}/PL!{CL[2]}{PR['B']['eps']}")   # 用公司自己的本益比估少數股東的股權
_ncic = f"({I('nci0')}*1000/{shb})"
_adsw = f"((({I('tpw_A')}*B{VR['pm_ad']}+{I('tpw_B')}*C{VR['pm_ad']}+{I('tpw_C')}*D{VR['pm_ad']})*(B{VR['x_dps']}-E{VR['pm_ad']}))*1000/{shb})"
for k, d_, c_ in (("x_new", "0", "0"), ("x_cmp", "0", "-" + _ncic), ("x_dcf", _ncid, "0"), ("x_old", _ncid, "-" + _ncic), ("x_eq", _ncie, "0"), ("x_pe", _ncip, "0"), ("x_dts", "0", _adsw)):
    rr_ = VR[k]
    put(V, f"E{rr_}", f"=B{VR['tpdcf']}+{d_}", None, None, "#,##0.00"); put(V, f"F{rr_}", f"=B{VR['tpcomp']}+{c_}", None, None, "#,##0.00")
    put(V, f"B{rr_}", f"={I('w_dcf')}*E{rr_}+(1-{I('w_dcf')})*F{rr_}", None, None, "#,##0.00"); put(V, f"C{rr_}", f"=B{rr_}/B{VR['px']}-1", None, None, "0.0%")
    put(V, f"D{rr_}", "=" + RT5(f"C{rr_}"))
put(V, f"B{VR['x_gm']}", f"=PL!{CL[9]}{PR['B']['game']}/PL!{CL[2]}{PR['B']['game']}-1", None, None, "0.0%")
put(V, f"B{VR['x_dps']}", "=Peers!$C$DPSROW", None, None, "0.000")

# SBC 加回 DCF 讀數
for s_ in "ABC":
    c = SC[s_]
    put(V, f"{c}{VR['sb_pvx']}", f"=SUM(DCF!{CL[3]}{SBR[s_]['pv']}:{CL[9]}{SBR[s_]['pv']})", None, None, "#,##0.0")
    nop = f"PL!{CL[9]}{PR[s_]['rev']}*{I('sbc_pct')}*(1-{I('tax')})*(1+$B${VR['g']})"   # 只算加回部分；標準部分已在 EV
    _w = f"{c}{VR['waccs']}"
    tv = f"{nop}*(1-$B${VR['g']}/{_w})/({_w}-$B${VR['g']})/(1+{_w})^(DCF!{CL[9]}6+0.5)"
    put(V, f"{c}{VR['sb_ev']}", f"={c}{VR['ev']}+({c}{VR['sb_pvx']}-SUM(DCF!{CL[3]}{DR[s_]['pv']}:{CL[9]}{DR[s_]['pv']}))+{tv}", None, None, "#,##0.0")
    put(V, f"{c}{VR['sb_shv']}", f"=({c}{VR['sb_ev']}+{c}{VR['nd']}+{c}{VR['ivs']})*(1-{I('nci_ev')})*1000/{c}{VR['shd']}", None, None, "#,##0.00")
    put(V, f"{c}{VR['sb_d12']}", f"={c}{VR['sb_shv']}*(1+$B${VR['ke']})^(({I('tp_date')}-{I('val_date')})/365)-{I('dps0')}*(({I('tp_date')}-{I('val_date')})/365)", None, None, "#,##0.00")
put(V, f"B{VR['sb_tpd']}", f"={I('tpw_A')}*B{VR['sb_d12']}+{I('tpw_B')}*C{VR['sb_d12']}+{I('tpw_C')}*D{VR['sb_d12']}", None, None, "#,##0.00")
put(V, f"B{VR['sb_tp']}", f"={I('w_dcf')}*B{VR['sb_tpd']}+(1-{I('w_dcf')})*B{VR['tpcomp']}", None, None, "#,##0.00")
put(V, f"B{VR['sb_dif']}", f"=B{VR['sb_tpd']}-B{VR['tpdcf']}", None, None, "#,##0.00")

# =====================================================================================
# Peers 頁
# =====================================================================================
PE = S["Peers"]
put(PE, "A1", "Peers — 同業現價 P/S（Comparable 主腿，分兩組）與歷史相對倍數 rel_mult（標記 Analogy／Derived）", BOLD)
put(PE, "A2", f"來源：software_ai/data/relmult_hist/out/{PPF}（市值 ÷ 最新 TTM 營收；價格日 {PS_ASOF.isoformat()}，股數與 TTM 營收見 data/px/peer_fundamentals_{PX.DATE}.csv）。Media 組＝LY Corporation、NAVER、Kakao、Meta、Pinterest、The Trade Desk（v0.1 的同業集合，對應 Media&IP 與インターネット広告兩分部）；Game 組＝CAPCOM、KONAMI、NEXON、SQUARE ENIX、BANDAI NAMCO、KOEI TECMO、任天堂（日本遊戲 7 家，對應ゲーム分部）。同業名單在看 Comparable 結果前已定（README『Comparable 分部 P/S 加總』）。不含日本廣告代理：電通的現行 P/S 列在本頁最下方作對照，歷史相對倍數尚未把它納入；博報堂無資料。逾期＝資料日與現價基準日相差超過 2 個交易日（第 15 條）。", None)
for j, h in enumerate(["公司（組）", "代號", "P/S", "價格日", "逾期", "幣別", "來源"]):
    put(PE, f"{L(j+1)}3", h, BOLD, HDR)
PEG = {}
for i_, (g_, tk_, nm_, ps_, dt_, cu_) in enumerate(PSROWS):
    rr_ = 4 + i_
    PEG.setdefault(g_, [rr_, rr_])[1] = rr_
    put(PE, f"A{rr_}", f"{nm_}（{g_}）"); put(PE, f"B{rr_}", tk_); put(PE, f"C{rr_}", ps_, BLUE, None, "0.00"); put(PE, f"D{rr_}", dt_, None, None, "yyyy-mm-dd")
    put(PE, f"E{rr_}", f'=IF(NETWORKDAYS(D{rr_},{I("px_date")})-1>2,"逾期","正常")'); put(PE, f"F{rr_}", cu_)
    put(PE, f"G{rr_}", f"{PPF}（Analogy）")
PE_MED = 4 + len(PSROWS) + 1
PM = {}
rr_ = PE_MED
for g_ in SEGGRP:
    f_, l_ = PEG[g_]
    PM[g_] = rr_
    put(PE, f"A{rr_}", f"{g_} 組同業中位 P/S", BOLD); put(PE, f"C{rr_}", f"=MEDIAN(C{f_}:C{l_})", None, None, "0.00")
    put(PE, f"A{rr_+1}", f"{g_} 組第 1 四分位（Sens 低）"); put(PE, f"C{rr_+1}", f"=QUARTILE(C{f_}:C{l_},1)", None, None, "0.00")
    put(PE, f"A{rr_+2}", f"{g_} 組第 3 四分位（Sens 高）"); put(PE, f"C{rr_+2}", f"=QUARTILE(C{f_}:C{l_},3)", None, None, "0.00")
    rr_ += 3
for g_ in SEGGRP:
    put(PE, f"A{rr_}", f"對照：資料庫最近一季（2026-09-30）{g_} 組同業中位 P/S（{PSDBN[g_]} 家有值）"); put(PE, f"C{rr_}", PSDB[g_], BLUE, None, "0.00")
    rr_ += 1
for g_ in SEGGRP:
    if f"psm_{g_.lower()}" not in OVR:
        IN[f"E{INR['psm_' + g_.lower()]}"].value = f"=Peers!$C${PM[g_]}"
RM0 = rr_ + 2
put(PE, f"A{RM0-1}", "歷史相對倍數 rel_mult（G5 第 1 條）：讀 software_ai/data/relmult_hist/out/cyberagent.json 各組讀數（P/S 與 PSG 兩條序列；標 Derived）。相對值＝本公司全公司 P/S ÷ 該組同業中位（分部沒有自己的市值，見 README）。", BOLD)
RMH = ["群組", "P/S 讀數", "PSG 讀數", "幾何平均（基準）", "PSG／P/S 差異", "差異大於 30%", "成長比", "本公司 TTM 營收成長", "同業 TTM 營收成長中位", "只用 P/S", "只用 PSG", "sens.low", "sens.high", "有效點 P/S", "有效點 PSG", "基準來源"]
for j, h in enumerate(RMH):
    put(PE, f"{L(j+1)}{RM0}", h, BOLD, HDR)
fm_ = [None, "0.000", "0.000", "0.000", "0.0%", None, "0.000", "0.0%", "0.0%", "0.000", "0.000", "0.000", "0.000", "0", "0", None]
for gi_, g_ in enumerate(SEGGRP):
    d_ = RMG[g_]
    vals_ = [g_, d_["ps_reading"], d_["psg_reading"], d_["geo_base"], d_["divergence"], "是" if d_["divergence_gt_30pct"] else "否", d_["growth_ratio"]["value"], d_["growth_ratio"]["company_g"], d_["growth_ratio"]["peer_median_g"],
             d_["sens"]["ps_only"], d_["sens"]["psg_only"], d_["sens"]["low"], d_["sens"]["high"], d_["valid_points"]["ps"], d_["valid_points"]["psg"], d_["base_source"]]
    for j, (v_, f_) in enumerate(zip(vals_, fm_)):
        put(PE, f"{L(j+1)}{RM0+1+gi_}", v_, BLUE if j and j < 15 and not isinstance(v_, str) else None, None, f_)
put(PE, f"A{RM0+4}", "成長比基礎：TTM（NTM 未取得）。PSG 讀數＝PSG 歷史相對中位數 × 成長比；基準＝P/S 讀數與 PSG 讀數的幾何平均。Comparable 倍數為 P/S，與 rel_mult 同口徑（G6）。" + "".join(
    f"{g_} 組：P/S 讀數 {RMG[g_]['ps_reading']:.3f}、PSG 讀數 {RMG[g_]['psg_reading']:.3f}，差異 {RMG[g_]['divergence']*100:.1f}%（{'超過' if RMG[g_]['divergence_gt_30pct'] else '未超過'} 30%）；成長比 {RMG[g_]['growth_ratio']['value']:.3f}（本公司 TTM 成長 {RMG[g_]['growth_ratio']['company_g']*100:.1f}%、同業中位 {RMG[g_]['growth_ratio']['peer_median_g']*100:.1f}%，同業有值 {RMG[g_]['growth_ratio']['n_peers']}／{RMG[g_]['growth_ratio']['n_peers_listed']} 家）；有效點 P/S {RMG[g_]['valid_points']['ps']}、PSG {RMG[g_]['valid_points']['psg']}。" for g_ in SEGGRP) +
    " 兩組 P/S 序列 20 季、PSG 序列 12 季（PSG 需 4 季基期，序列較短）。rel_mult 取全公司相對值的原因與限制：本公司廣告代理營收以毛額認列、P/S 結構性低於淨額認列的同業，全公司相對值把這個折價帶進每個分部（對ゲーム分部可能偏低）；這是分部沒有自己市值時的近似，見 README。", None)
DPS_ROW = RM0 + 6
_dj = os.path.join(DATA, "relmult_hist", "out", "peer_ps_%s_dentsu.json" % PX.DATE)
if not os.path.exists(_dj):      # 每週換價時電通的檔可能還沒產生：取最近一份
    import glob as _gl
    _dj = sorted(_gl.glob(os.path.join(DATA, "relmult_hist", "out", "peer_ps_2*_dentsu.json")))[-1]
_dd = json.load(open(_dj, encoding="utf-8"))
put(PE, f"A{DPS_ROW}", f"對照：電通集團現行 P/S（{_dd['as_of']}；日本廣告代理，營收同為毛額；不在 Media 組內，不進目標價）"); put(PE, f"C{DPS_ROW}", _dd["companies"]["dentsu"]["own_ps"], BLUE, None, "0.00"); put(PE, f"G{DPS_ROW}", os.path.basename(_dj) + "（Analogy）")
V[f"B{VR['x_dps']}"].value = f"=Peers!$C${DPS_ROW}"
PE.column_dimensions["A"].width = 34; PE.column_dimensions["G"].width = 40

# =====================================================================================
# RevDCF
# =====================================================================================
RV = S["RevDCF"]
put(RV, "A1", "RevDCF — 現價隱含什麼（情境 B 營收路徑；以封閉解反解 FY2029–FY2033 統一營業利益率，其餘輸入不變）", BOLD)
put(RV, "A2", "FCFF 對 FY2029–FY2033 營業利益率為線性，故以 m＝0 與 m＝1 兩個端點求 EV，線性內插到現價所需 EV。永續價值亦隨 FY2033 營業利益率線性變動。", None)
RVR = {}
r = 4
for k, lab in (("px", "現價（日圓）"), ("eqt", "現價隱含股權價值（十億日圓）"), ("evr", "現價隱含企業價值 EV（十億日圓；先除以 1 − 非控制權益占比，再加有效淨債務、減投資證券計入額）"),
               ("ev0", "EV(m＝0)"), ("ev1", "EV(m＝1)"), ("m1", "現價隱含 FY2029–FY2033 營業利益率"), ("m0", "模型情境 B FY2029–FY2033 平均營業利益率"),
               ("sps", "P/S 主腿：現價 ÷ 模型每股價值（現價／Comparable）"), ("smul", "P/S 主腿：現價隱含股權價值／目標時點 TTM 合併營收（倍）"), ("smod", "P/S 主腿：模型加總／同一營收（倍，含 rel_mult）"),
               ("rv0", "模型情境 B FY2029 營收（十億日圓）"), ("w0", "模型 WACC")):
    RVR[k] = r; put(RV, f"A{r}", lab); r += 1
RB = PR["B"]; DB = DR["B"]
yrs_c = [CL[5], CL[6], CL[7], CL[8], CL[9]]
put(RV, f"B{RVR['px']}", f"={I('px')}", None, None, "#,##0.00")
put(RV, f"B{RVR['eqt']}", f"=B{RVR['px']}*{sh}/1000", None, None, "#,##0")
put(RV, f"B{RVR['evr']}", f"=B{RVR['eqt']}/(1-{I('nci_ev')})+{I('nd_eff')}-{I('ivs0')}*{I('ivs_pct')}", None, None, "#,##0")


def ev_expr(m):
    parts = [f"SUM(DCF!{CL[3]}{DB['pv']}:{CL[4]}{DB['pv']})"]
    for c in yrs_c:
        parts.append(f"(({m})*PL!{c}{RB['rev']}*(1-{I('tax')})+PL!{c}{RB['rev']}*({I('da_pct')}-{I('cx_pct')})-DCF!{c}{DB['wc']})*DCF!{c}$7*DCF!{c}$5")
    parts.append(f"({m})*PL!{CL[9]}{RB['rev']}*(1-{I('tax')})*(1+Val!$B${VR['g']})*(1-Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{CL[9]}$7*(1+Val!$B${VR['wacc']})^(-0.5)")
    return "+".join(parts)


put(RV, f"B{RVR['ev0']}", "=" + ev_expr("0"), None, None, "#,##0")
put(RV, f"B{RVR['ev1']}", "=" + ev_expr("1"), None, None, "#,##0")
put(RV, f"B{RVR['m1']}", f"=(B{RVR['evr']}-B{RVR['ev0']})/(B{RVR['ev1']}-B{RVR['ev0']})", None, None, "0.0%")
put(RV, f"B{RVR['m0']}", "=AVERAGE(" + ",".join(f"PL!{c}{RB['om']}" for c in yrs_c) + ")", None, None, "0.0%")
put(RV, f"B{RVR['sps']}", f"=B{RVR['px']}/Val!C{VR['pm_ps']}", None, None, "0.00")
put(RV, f"B{RVR['smul']}", f"=B{RVR['eqt']}/Val!C{VR['pm_rev']}", None, None, "0.00")
put(RV, f"B{RVR['smod']}", f"=Val!C{VR['pm_ev']}/Val!C{VR['pm_rev']}", None, None, "0.00")
put(RV, f"B{RVR['rv0']}", f"=PL!{CL[5]}{RB['rev']}", None, None, "#,##0")
put(RV, f"B{RVR['w0']}", f"=Val!B{VR['wacc']}", None, None, "0.00%")
r += 1
RVR["sum"] = r
put(RV, f"A{r}", f'="現價隱含 FY2029–FY2033 營業利益率約 "&TEXT(B{RVR["m1"]},"0.0%")&"，模型情境 B 平均 "&TEXT(B{RVR["m0"]},"0.0%")&"；現價隱含 EV "&TEXT(B{RVR["evr"]},"#,##0")&" 十億日圓；現價隱含 P/S "&TEXT(B{RVR["smul"]},"0.00")&" 倍，P/S 主腿模型 "&TEXT(B{RVR["smod"]},"0.00")&" 倍。"')
RV.column_dimensions["A"].width = 80

# =====================================================================================
# Recon
# =====================================================================================
RC = S["Recon"]
put(RC, "A1", "Recon — 公司指引、市場共識與模型的差距（Interested-party；FY2027 營業利益率採公司預想，其餘只作對照）", BOLD)
put(RC, "A2", "指引來源：決算短信 FY2026（2026-11-11）的 FY2027 預想；公司只給合併指引，無分部指引。公司初期指引過去低於實績（FY2026 初期營業利益 50–60 十億日圓，實績 77.2）。共識：FY2027 營收與 EPS 共識未取得；平均目標價為財報前。", None)
for j, h in enumerate(["項目", "年度", "模型情境 B", "公司指引", "差距（模型 ÷ 指引 − 1）", "說明"]):
    put(RC, f"{L(j+1)}4", h, BOLD, HDR)
RCR = {}
r = 5
GUIDE = [("rev", "合併營收", PR["B"]["rev"], FX.get("公司指引：營收", "FY2027") / 1000, "公司 FY2027 預想 1,070（+10.2%）", "#,##0.0"),
         ("oi", "合併營業利益", PR["B"]["oi"], FX.get("公司指引：營業利益", "FY2027") / 1000, "公司 FY2027 預想 66.0（−14.6%）；模型 FY2027 採公司預想的營業利益率，營收自估，FY2028 起回到 FY2026 分部利益率", "#,##0.0"),
         ("nio", "歸屬母公司淨利", PR["B"]["nio"], FX.get("公司指引：歸屬母公司淨利", "FY2027") / 1000, "公司 FY2027 預想 35.0", "#,##0.0")]
for k, lab, prow, g, note, fm in GUIDE:
    RCR[k] = r
    put(RC, f"A{r}", lab); put(RC, f"B{r}", "FY2027E")
    put(RC, f"C{r}", f"=PL!{CL[3]}{prow}", None, None, fm)
    put(RC, f"D{r}", g, BLUE, None, fm)
    put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
    put(RC, f"F{r}", note)
    r += 1
RCR["eps"] = r
put(RC, f"A{r}", "EPS：模型（稀釋）vs 公司預想 EPS"); put(RC, f"B{r}", "FY2027E")
put(RC, f"C{r}", f"=PL!{CL[3]}{PR['B']['eps']}", None, None, "#,##0.00"); put(RC, f"D{r}", 69.01, BLUE, None, "#,##0.00")
put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%"); put(RC, f"F{r}", "公司預想 EPS 69.01（基本口徑，Interested-party）")
r += 2
RCR["cons"] = r
put(RC, f"A{r}", "市場共識（未取得：FY2027 營收與 EPS；平均目標價 1,801.88 為 2026-10-22 財報前）", BOLD); r += 1
put(RC, f"A{r}", "共識目標價 vs 加權目標價"); put(RC, f"C{r}", f"=Val!B{VR['tp']}", None, None, "#,##0.00"); put(RC, f"D{r}", f"={I('cons_tp')}", None, None, "#,##0"); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
put(RC, f"F{r}", "共識過期（FY2026 決算前）；來源誘因：賣方預估")
RCR["tpc"] = r; r += 2
RCR["sbc"] = r
put(RC, f"A{r}", "DCF（股票薪酬加回）每股價值與目標價（只作對照，不進加權目標價）", BOLD); r += 1
put(RC, f"A{r}", "標準 DCF 目標價 vs SBC 加回 DCF 目標價（日圓）"); put(RC, f"C{r}", f"=Val!B{VR['tpdcf']}", None, None, "#,##0.00"); put(RC, f"D{r}", f"=Val!B{VR['sb_tpd']}", None, None, "#,##0.00"); put(RC, f"E{r}", f"=D{r}/C{r}-1", None, None, "0.00%")
put(RC, f"F{r}", "股票薪酬 FY2026 占營收 0.049%（實績），高案 0.2% 只作量級")
RCR["sbc_d"] = r; r += 1
put(RC, f"A{r}", "情境 B 每股價值（評價日）：標準 vs SBC 加回"); put(RC, f"C{r}", f"=Val!C{VR['shv']}", None, None, "#,##0.00"); put(RC, f"D{r}", f"=Val!C{VR['sb_shv']}", None, None, "#,##0.00"); put(RC, f"E{r}", f"=D{r}/C{r}-1", None, None, "0.00%")
RCR["sbc_s"] = r; r += 2
RCR["rev_solve"] = r
RVS = (SENS or {}).get("reverse") or {}
put(RC, f"A{r}", "反解（第 4 條）：主導變數整本重算，使加權目標價等於現價所需的值", BOLD); r += 1
put(RC, f"A{r}", "主導變數：全公司營業利益率調整（百分點；基準 0，FY2027–FY2033 同值）"); put(RC, f"C{r}", f"={I('opm_adj')}", None, None, "0.00%"); put(RC, f"F{r}", "基準 0＝分部營業利益率持平於 FY2026 實績")
RCR["sv_base"] = r; r += 1
put(RC, f"A{r}", "支持現價所需的調整（整本重算，割線法）"); put(RC, f"C{r}", RVS.get("x"), None, None, "0.00%"); put(RC, f"F{r}", "sens_cyberagent.py 逐次整本以 LibreOffice 重算；Derived")
RCR["sv_x"] = r; r += 1
put(RC, f"A{r}", "所需值 − 基準（百分點）"); put(RC, f"C{r}", f"=IF(C{r-1}=\"\",\"\",(C{r-1}-C{r-2})*100)", None, None, "0.00")
RCR["sv_d"] = r; r += 1
put(RC, f"A{r}", "代入所需值後的加權目標價（整本重算，日圓）與現價"); put(RC, f"C{r}", RVS.get("tp"), None, None, "#,##0.00"); put(RC, f"D{r}", f"={I('px')}", None, None, "#,##0.00"); put(RC, f"E{r}", f"=IF(C{r}=\"\",\"\",C{r}/D{r}-1)", None, None, "0.00%"); put(RC, f"F{r}", "差距應接近零")
RCR["sv_tp"] = r; r += 1
RVG = (SENS or {}).get("reverse_game") or {}
put(RC, f"A{r}", "買進與中立的分界：加權目標價＝現價 × 1.25 時的遊戲成長率（FY2027 值，之後線性走到 FY2033；整本重算）"); put(RC, f"C{r}", RVG.get("x"), None, None, "0.0%"); put(RC, f"D{r}", f"={I('gmg27')}", None, None, "0.0%"); put(RC, f"E{r}", RVG.get("tp"), None, None, "#,##0.00"); put(RC, f"F{r}", "C＝分界、D＝模型基準、E＝代入分界後的加權目標價；基準高於分界＝買進，低於＝中立；Derived")
RCR["sv_game"] = r; r += 1
RVB = (SENS or {}).get("reverse_beta") or {}
put(RC, f"A{r}", "β 的評等分界：加權目標價＝現價 × 1.25 時的 β（調整後；整本重算）"); put(RC, f"C{r}", RVB.get("x"), None, None, "0.000"); put(RC, f"D{r}", f"={I('beta')}", None, None, "0.000"); put(RC, f"E{r}", RVB.get("tp"), None, None, "#,##0.00"); put(RC, f"F{r}", "C＝分界、D＝模型基準、E＝代入分界後的加權目標價；基準低於分界＝買進，高於＝中立；Derived")
RCR["sv_beta"] = r; r += 2
put(RC, f"A{r}", "未找到：廣告搜尋占比與媒體類別、廣告分部毛利率、token 量與代理任務量、FY2027 營收與 EPS 共識、最近四季分部 EBITDA、博報堂 P/S、第二來源現價（見研究包第 9 節）。", None)
RC.column_dimensions["A"].width = 70; RC.column_dimensions["F"].width = 70

# 合理性關卡
put(V, f"B{VR['z_dcf']}", f"=B{VR['tpdcf']}/B{VR['px']}", None, None, "0.00")
put(V, f"C{VR['z_dcf']}", f'=IF(OR(B{VR["z_dcf"]}<0.25,B{VR["z_dcf"]}>4),"觸發","正常")')
put(V, f"B{VR['z_ev']}", f"=MIN(B{VR['ev']}:D{VR['ev']})", None, None, "#,##0")
put(V, f"C{VR['z_ev']}", f'=IF(B{VR["z_ev"]}<0,"觸發","正常")')
put(V, f"B{VR['z_rec']}", f"=B{VR['rec']}")
put(V, f"C{VR['z_rec']}", f'=IF(OR(B{VR["rec"]}="強力放空",B{VR["rec"]}="強力買進"),"觸發","正常")')
put(V, f"B{VR['z_rev']}", f"=Recon!E{RCR['rev']}", None, None, "0.0%")
put(V, f"C{VR['z_rev']}", f'=IF(ABS(B{VR["z_rev"]})>0.1,"觸發","正常")')
put(V, f"B{VR['z_ebt']}", f"=Recon!E{RCR['oi']}", None, None, "0.0%")
put(V, f"C{VR['z_ebt']}", f'=IF(ABS(B{VR["z_ebt"]})>0.1,"觸發","正常")')
put(V, f"B{VR['z_any']}", f'=IF(COUNTIF(C{VR["z_dcf"]}:C{VR["z_ebt"]},"觸發")>0,"有觸發：見 README 診斷結論","無觸發")')

# =====================================================================================
# Sens
# =====================================================================================
SE = S["Sens"]
put(SE, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿以 LibreOffice 重算；加權目標價與 DCF 目標價取自重算後的 Val 頁。", BOLD)
put(SE, "A2", "相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。各案例鍵與 In 頁鍵相同；本頁值為重算值（sens_cyberagent.py），In 頁改過而未重跑時模型狀態顯示 STALE。", None)
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "說明", "收支關卡 B（五年，十億日圓）", "DCF 目標價", "投資建議"]):
    put(SE, f"{L(j+1)}3", h, BOLD, HDR)
EXCL = {"data_date", "px_date", "rf_date", "cons_date", "val_date", "tp_date", "fye", "px", "sh_out", "sh_tsy", "sh_dil", "cb_face", "cb_cp", "cb_book", "cb_conv", "sh_bas", "kd", "cash0", "debt0", "nd0", "nd_eff",
        "dps0", "cons_tp", "rf", "inv_flat", "ad_emp", "work_days", "cpt"}
SENS_DEF = []
for k in INR:
    if k in NAMES_SCN or k in EXCL: continue
    row_ = [x for x in IN_ROWS if x[0] == k][0]
    lo, base, hi = row_[3], row_[4], row_[5]
    if lo is not None and lo != base: SENS_DEF.append((k, "低", lo, row_[1]))
    if hi is not None and hi != base: SENS_DEF.append((k, "高", hi, row_[1]))
def _cb(key_):
    return ";".join(f"rel_{g_.lower()}={RMG[g_]['sens'][key_]}" for g_ in SEGGRP)


_gd = 66 / 1070 - FX.get("合併營業利益", "FY2026（") / FX.get("合併營收", "FY2026（")
COMBO = {"@guide_all": ("opm_adj、opm27", f"opm_adj={_gd:.6f};opm27=0", "公司 FY2027 預想的營業利益率全期都不回升（FY2027–FY2033 都比 FY2026 實績低約 1.8 個百分點）"),
         "@game35": ("gmg27", "gmg27=0.035", "遊戲成長 FY2027 為 3.5%（之後線性走到 1%）"),
         "@game35_guide": ("gmg27、opm27", "gmg27=0.035;opm27=0", "遊戲成長 3.5%，且 FY2027 不採公司預想的利益率"),
         "@beta_inv": ("beta", "beta=0.7856", "β 只用 Investing.com 的 0.68（調整後 0.79）；其餘不變"),
         "@single_ps": ("psm_game、rel_game", f"psm_game={PSQ['Media'][1]};rel_game={RELR['Media'][0]}", "原 v0.1『全公司單一 P/S』讀數：Game 組改用 Media 組的同業中位 P/S 與 rel_mult（三分部同倍數）；其餘不變"),
         "@rel_one": ("rel_media、rel_game", "rel_media=1;rel_game=1", "分部相對倍數 1.00（兩組同時；Assumed 讀數，分部與同業同倍數）"),
         "@rel_one_game": ("rel_game", "rel_game=1", "ゲーム分部相對倍數 1.00（Media 組維持全公司相對值）"),
         "@rel_one_media": ("rel_media", "rel_media=1", "Media&IP 與インターネット広告 相對倍數 1.00（Game 組維持全公司相對值）"),
         "@ps_db": ("psm_media、psm_game", f"psm_media={PSDB['Media']};psm_game={PSDB['Game']}", f"同業 P/S＝資料庫最近一季（2026-09-30）中位（Media 組 {PSDBN['Media']} 家、Game 組 {PSDBN['Game']} 家有值）；其餘不變"),
         "@rel_ps_only": ("rel_media、rel_game", _cb("ps_only"), "相對倍數只用 P/S 讀數（兩組同時，ps_only）"),
         "@rel_psg_only": ("rel_media、rel_game", _cb("psg_only"), "相對倍數只用 PSG 讀數（兩組同時，psg_only）"),
         "@p_route": ("p_f、p_c、p_o、route_cheap", f"p_f={pf['Sol'][0]};p_c={pf['Sol'][1]};p_o={pf['Sol'][2]};route_cheap=0.7", "模型組合：token 價格取 Sol 級，但 70% token 路由到 Luna 級便宜模型"),
         "@w_dcf70": ("w_dcf", "w_dcf=0.7", "DCF 權重 70%（顯示評等翻轉點；其餘不變）"),
         "@conv": ("cb_conv", "cb_conv=1", "轉換公司債兩個方法都視為轉換：債務扣除、股數加 26.51 百萬股"),
         "@cbdebt": ("cb_mode", "cb_mode=0", "轉換公司債三情境都當債務（前次口徑）")}
for ck, (kt, vv_, lab_) in COMBO.items():
    SENS_DEF.append((ck, "聯動", vv_, lab_))
r = 4
SE_ROWS = []
SE_ROW_OF = {}
sj = (SENS or {}).get("cases", {})
for k, side, v, lab in SENS_DEF:
    put(SE, f"A{r}", f"{lab}" if k.startswith("@") else (f"{lab}：{side}（上界：只動價格一邊，未連動路由）" if (k in ("p_f", "p_c", "p_o") and side == "高") else f"{lab}：{side}"))
    put(SE, f"B{r}", f"基準 → {v}")
    put(SE, f"C{r}", side)
    cs = sj.get(f"{k}|{side}")
    if cs:
        put(SE, f"D{r}", cs["tp"], None, None, "#,##0.00"); put(SE, f"H{r}", cs["gate"], None, None, "#,##0.0")
        put(SE, f"I{r}", cs["dcf"], None, None, "#,##0.00"); put(SE, f"J{r}", cs["rec"])
    put(SE, f"E{r}", f"=IF(D{r}=\"\",\"\",D{r}/$D$BASEROW-1)", None, None, "0.0%")
    put(SE, f"F{r}", COMBO[k][0] if k.startswith("@") else k)
    put(SE, f"G{r}", ("重算值（sens_cyberagent.py；聯動案例）" if k.startswith("@") else "重算值（sens_cyberagent.py）") if cs else "未重算")
    SE_ROWS.append(r); SE_ROW_OF[k] = r; r += 1
SE_END = r - 1
r += 1
SE_BASE = r
put(SE, f"A{r}", "基準加權目標價（日圓）"); put(SE, f"D{r}", f"=Val!B{VR['tp']}", None, None, "#,##0.00")
for rr_ in SE_ROWS:
    SE[f"E{rr_}"].value = SE[f"E{rr_}"].value.replace("BASEROW", str(SE_BASE))
r += 1
SE_STALE = r
put(SE, f"A{r}", "Sens 重跑時的基準加權目標價（日圓）"); put(SE, f"D{r}", (SENS or {}).get("base_tp"), None, None, "#,##0.00")
r += 1
num_inputs = [(k, [x for x in IN_ROWS if x[0] == k][0]) for k in INR]
SE_FP = r
put(SE, f"A{r}", "In 頁輸入指紋（現值：基準欄 E 數值型輸入的加權和）")
fp_terms = []
for i_, (k, row_) in enumerate(num_inputs):
    if isinstance(row_[4], (int, float)) and not isinstance(row_[4], bool):
        fp_terms.append(f"{(i_ % 7) + 1}*In!E{INR[k]}")
fp_terms += [f"{(i_ % 4) + 1}*Peers!C{4 + i_}" for i_ in range(len(PSROWS))]
put(SE, f"D{r}", "=" + "+".join(fp_terms), None, None, "0.000000")
r += 1
SE_FP0 = r
put(SE, f"A{r}", "In 頁輸入指紋（Sens 重跑時）"); put(SE, f"D{r}", (SENS or {}).get("fp"), None, None, "0.000000")
r += 1
SE_STATUS = r
put(SE, f"A{r}", "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 sens_cyberagent.py）")
put(SE, f"D{r}", f'=IF(ABS(D{SE_FP}-D{SE_FP0})<0.000001,"CURRENT","STALE")')
r += 1
SE_BID = r
fp_val = sum(((i_ % 7) + 1) * row_[4] for i_, (k, row_) in enumerate(num_inputs) if isinstance(row_[4], (int, float)) and not isinstance(row_[4], bool))
fp_val += sum(((i_ % 4) + 1) * PSROWS[i_][3] for i_ in range(len(PSROWS)))
BUILD_ID = "cyberagent-v%s-%s" % (VER, hashlib.sha1(f"{fp_val:.6f}".encode()).hexdigest()[:10])
put(SE, f"A{r}", "build_id（README、Sens、HTML 三處相同）"); put(SE, f"D{r}", BUILD_ID)
r += 2
SE_TORN = r
put(SE, f"A{r}", "龍捲風圖說明：|相對基準| ≥ 10% 的案例列在前，未達者摺疊；全部案例見上表。", None)
SE.column_dimensions["A"].width = 60

# =====================================================================================
# README
# =====================================================================================
RD = S["README"]
BELOW = f'(COUNTIF(Sens!$J${SE_ROWS[0]}:$J${SE_ROWS[-1]},"放空")+COUNTIF(Sens!$J${SE_ROWS[0]}:$J${SE_ROWS[-1]},"強力放空")+COUNTIF(Sens!$J${SE_ROWS[0]}:$J${SE_ROWS[-1]},"收支不足"))'
put(RD, "A1", f'="CyberAgent（4751）個股模型 v{VER}｜build_id "&Sens!D{SE_BID}&"｜資料截止日 "&TEXT({I("data_date")},"yyyy-mm-dd")&"｜成品日 {BUILDDATE.isoformat()}｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜評價日 "&TEXT({I("val_date")},"yyyy-mm-dd")&"｜目標時點 "&TEXT({I("tp_date")},"yyyy-mm-dd")&"（本版未做先驗；Tokenomics 快照 {TKV}；單位經濟模組在 In 頁自建，v0.2 改讀 unit_economics）"')
put(RD, "A2", f'="v0.3（2026-12-24，軟體線 43 檔目標價與論述檢查）：(1) 非控制權益兩條腿改用一致的做法：DCF 由帳面 × 1.5 改為整個股權價值 × "&TEXT({I("nci_ev")},"0%")&"（每年稅後淨利分給少數股東的比例；含淨現金）；Comparable 不再扣（P/S 的市值只含母公司股東，再扣是扣兩次）。(2) Comparable 每股改除以基本流通股數。(3) FY2027 營業利益率採公司預想（6.2%），FY2028 起回到 FY2026 分部利益率。(4) 稅前負債成本由 1.0% 改為公債殖利率加 0.6 個百分點，原值低於公債殖利率。(5) 新增對照：舊做法的結果、非控制權益只按企業價值扣或改用本益比估的結果、廣告分部改用電通現行 P/S（Val 頁 0.9），以及遊戲成長率與 β 的評等分界（Recon 頁）。(6) β 補第二來源，兩來源 0.64 與 0.68 平均。(7) 轉換公司債逐情境判斷：每股價值高於轉換價 1,507 日圓就視為轉換。各項對目標價的影響見資料夾 README。現在的分界：遊戲 FY2027 成長率 "&TEXT(Recon!C{RCR["sv_game"]},"0.0%")&" 以上為買進、以下為中立，模型用 "&TEXT({I("gmg27")},"0.0%")&"。市場輸入讀共用資料檔：data/px/{PXF}、data/market_params_{PX.DATE}.json、relmult_hist/out/{PPF}、relmult_hist/out/cyberagent.json（方法 {RM_METHOD}）。前一版 v0.2.1：現金扣期末股利、補一年內到期借入金、FY2026 分部改讀決算短信原檔。v0.2：Comparable 改分部 P/S 加總，同業與基準的判準在看結果前寫定。未做：先驗、Tokenomics 自用 AI 讀法與 Wattonomics 對照、三層協調（不適用）。"')
put(RD, "A3", "命題：AI 進入日本網路廣告代理後，每單位廣告營收的變化＝AI 帶來的營收增量（聊天介面廣告回收、優化帶動預算）減去營收侵蝕（搜尋查詢分流到聊天介面）減去向模型商購買的推論成本；廣告代理按毛額認列營收，邊際只是毛利率扣變動費用。以三情境檢驗淨效果的正負與大小。")
put(RD, "A4", f'="核心問題：FY2033E 的 AI 淨效果（營業利益）在情境 A／B／C 分別為 "&TEXT(Val!B{VR["ai_B"]},"#,##0.0")&"／"&TEXT(Val!C{VR["ai_B"]},"#,##0.0")&"／"&TEXT(Val!D{VR["ai_B"]},"#,##0.0")&" 十億日圓；公司廣告分部營業利益率僅約 3.8%，AI 對整體利益的影響相對遊戲分部（營業利益占比最大）是否可忽略。"')
put(RD, "A5", f'="投資建議："&Val!B{VR["rec"]}&"——在三情境權重 "&TEXT({I("tpw_A")},"0%")&"／"&TEXT({I("tpw_B")},"0%")&"／"&TEXT({I("tpw_C")},"0%")&"、分部 P/S 加總（Comparable 主腿；各組同業中位 P/S × 該組 rel_mult）的基準假設下；加權目標價 "&TEXT(Val!B{VR["tp"]},"#,##0.0")&" 日圓，上檔空間 "&TEXT(Val!B{VR["up"]},"+0.0%;-0.0%")&"（現價 "&TEXT({I("px")},"#,##0.0")&"，"&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤，Yahoo Finance 單一來源）；收支關卡："&Val!B{VR["gate_chk"]}&"。"')
put(RD, "A6", f'="重點觀察 1：加權目標價 "&TEXT(Val!B{VR["tp"]},"#,##0.0")&"＝DCF "&TEXT(Val!B{VR["tpdcf"]},"#,##0.0")&" × "&TEXT({I("w_dcf")},"0%")&"＋Comparable（分部 P/S 加總）"&TEXT(Val!B{VR["tpcomp"]},"#,##0.0")&" × "&TEXT(1-{I("w_dcf")},"0%")&"；情境 A／B／C 為 "&TEXT(Val!B{VR["t_A"]},"#,##0.0")&"／"&TEXT(Val!B{VR["t_B"]},"#,##0.0")&"／"&TEXT(Val!B{VR["t_C"]},"#,##0.0")&"。同業 P/S 為 Analogy，rel_mult 為 Derived，β 為 Derived 但單一來源。"')
put(RD, "A7", f'="重點觀察 2：現價隱含 FY2029–FY2033 營業利益率 "&TEXT(RevDCF!B{RVR["m1"]},"0.0%")&"，模型情境 B 為 "&TEXT(RevDCF!B{RVR["m0"]},"0.0%")&"；DCF 的永續價值占 EV "&TEXT(Val!C{VR["tvsh"]},"0%")&"。"')
put(RD, "A8", f'="重點觀察 3：FY2033E AI 淨效果（營業利益）A／B／C＝"&TEXT(Val!B{VR["ai_B"]},"#,##0.0")&"／"&TEXT(Val!C{VR["ai_B"]},"#,##0.0")&"／"&TEXT(Val!D{VR["ai_B"]},"#,##0.0")&" 十億日圓；情境 B 推論成本 FY2033E "&TEXT(PL!{CL[9]}{PR["B"]["inf"]},"0.00")&" 十億日圓（占營收 "&TEXT(PL!{CL[9]}{PR["B"]["inf"]}/PL!{CL[9]}{PR["B"]["rev"]},"0.000%")&"），推論成本對估值不構成約束。"')
put(RD, "A9", f'="重點觀察 4：FY2027E 模型營收 "&TEXT(Recon!C{RCR["rev"]},"#,##0")&" 十億日圓，對公司預想 "&TEXT(Recon!D{RCR["rev"]},"#,##0")&" 為 "&TEXT(Recon!E{RCR["rev"]},"+0.0%;-0.0%")&"；營業利益模型 "&TEXT(Recon!C{RCR["oi"]},"0.0")&" 對公司預想 "&TEXT(Recon!D{RCR["oi"]},"0.0")&" 為 "&TEXT(Recon!E{RCR["oi"]},"+0.0%;-0.0%")&"。"')
put(RD, "A10", f'="重點觀察 5："&Val!B{VR["conf"]}&"。DCF 讀數 "&TEXT(Val!B{VR["tpdcf"]},"#,##0")&"（"&IF((Val!B{VR["tpdcf"]}/Val!B{VR["px"]}-1)>0.5,"強力買進",IF((Val!B{VR["tpdcf"]}/Val!B{VR["px"]}-1)>0.25,"買進",IF((Val!B{VR["tpdcf"]}/Val!B{VR["px"]}-1)>=-0.25,"中立",IF((Val!B{VR["tpdcf"]}/Val!B{VR["px"]}-1)>=-0.5,"放空","強力放空"))))&"區）、Comparable 讀數（分部 P/S 加總）"&TEXT(Val!B{VR["tpcomp"]},"#,##0")&"（"&IF(Val!B{VR["upc"]}>0.5,"強力買進",IF(Val!B{VR["upc"]}>0.25,"買進",IF(Val!B{VR["upc"]}>=-0.25,"中立",IF(Val!B{VR["upc"]}>=-0.5,"放空","強力放空"))))&"區），"&Val!B{VR["rec"]}&"是兩者平均；v0.1 的單一全公司 P/S 讀數在同日價為 "&TEXT(Val!B{VR["s1_tp"]},"#,##0")&"（"&IF((Val!B{VR["s1_tp"]}/Val!B{VR["px"]}-1)>0.5,"強力買進",IF((Val!B{VR["s1_tp"]}/Val!B{VR["px"]}-1)>0.25,"買進",IF((Val!B{VR["s1_tp"]}/Val!B{VR["px"]}-1)>=-0.25,"中立",IF((Val!B{VR["s1_tp"]}/Val!B{VR["px"]}-1)>=-0.5,"放空","強力放空"))))&"區）。改分部 P/S 加總縮小但未消除落差，詳見 A46。"')
put(RD, "A12", f'="重點觀察 6：收支關卡（FY2027–FY2031 FCFF 扣稅後利息與股利）A／B／C＝"&TEXT(Val!B{VR["gate_A"]},"#,##0")&"／"&TEXT(Val!B{VR["fcf_gate"]},"#,##0")&"／"&TEXT(Val!B{VR["gate_C"]},"#,##0")&" 十億日圓；WACC "&TEXT(Val!B{VR["wacc"]},"0.00%")&"，永續成長率 "&TEXT(Val!B{VR["g"]},"0.0%")&"（標準規格預設 3%，本模型改 2%）。"')
put(RD, "A11", f'="橫幅："&Val!B{VR["rec"]}&"，加權目標價 "&TEXT(Val!B{VR["tp"]},"#,##0")&"（上檔 "&TEXT(Val!B{VR["up"]},"+0.0%;-0.0%")&"）；"&Val!B{VR["conf"]}&"。買進界線（現價 × 1.25）"&TEXT({I("px")}*1.25,"#,##0.0")&"、強力買進界線（× 1.5）"&TEXT({I("px")}*1.5,"#,##0.0")&"；Sens 中立 "&COUNTIF(Sens!$J${SE_ROWS[0]}:$J${SE_ROWS[-1]},"中立")&"／買進 "&COUNTIF(Sens!$J${SE_ROWS[0]}:$J${SE_ROWS[-1]},"買進")&"／強力買進 "&COUNTIF(Sens!$J${SE_ROWS[0]}:$J${SE_ROWS[-1]},"強力買進")&"／低於中立 "&{BELOW}&"。"')
put(RD, "A46", f'="評等信度："&Val!B{VR["conf"]}&"（v0.1 差四級）。DCF 讀數 "&TEXT(Val!B{VR["tpdcf"]},"#,##0")&"（上檔 "&TEXT((Val!B{VR["tpdcf"]}/Val!B{VR["px"]}-1),"+0%;-0%")&"，"&IF((Val!B{VR["tpdcf"]}/Val!B{VR["px"]}-1)>0.5,"強力買進",IF((Val!B{VR["tpdcf"]}/Val!B{VR["px"]}-1)>0.25,"買進",IF((Val!B{VR["tpdcf"]}/Val!B{VR["px"]}-1)>=-0.25,"中立",IF((Val!B{VR["tpdcf"]}/Val!B{VR["px"]}-1)>=-0.5,"放空","強力放空"))))&"區）、Comparable 讀數（分部 P/S 加總）"&TEXT(Val!B{VR["tpcomp"]},"#,##0")&"（上檔 "&TEXT(Val!B{VR["upc"]},"+0%;-0%")&"，"&IF(Val!B{VR["upc"]}>0.5,"強力買進",IF(Val!B{VR["upc"]}>0.25,"買進",IF(Val!B{VR["upc"]}>=-0.25,"中立",IF(Val!B{VR["upc"]}>=-0.5,"放空","強力放空"))))&"區）；加權後的"&Val!B{VR["rec"]}&"是兩者平均；上檔 "&TEXT(Val!B{VR["up"]},"+0.0%;-0.0%")&"，買進邊界 +25%、強力買進邊界 +50%。(1) 改法的效果：同日價下，v0.1 的單一全公司 P/S 讀數為 "&TEXT(Val!B{VR["s1_tp"]},"#,##0")&"，分部 P/S 加總為 "&TEXT(Val!B{VR["tpcomp"]},"#,##0")&"（"&TEXT(Val!B{VR["s1_d"]},"+#,##0;-#,##0")&" 日圓）：Game 組同業中位 P/S "&TEXT({I("psm_game")},"0.00")&" 高於 Media 組 "&TEXT({I("psm_media")},"0.00")&"，ゲーム分部占 TTM 營收約三成。(2) 不能讀成精確值的原因：廣告代理（約半數營收）按毛額認列、營業利益率 3.8%，同業 P/S 為淨額認列的平台與遊戲公司，本公司現行 P/S 只有同業加權中位的 "&TEXT(Val!B{VR["c_ratio"]},"0.00")&" 倍；分部沒有自己的市值，取不到分部歷史相對序列，兩組 rel_mult 都是全公司歷史相對倍數（Media "&TEXT({I("rel_media")},"0.000")&"、Game "&TEXT({I("rel_game")},"0.000")&"，Derived），把全公司的毛額折價也帶進ゲーム分部（可能低估），而 1.00 讀數（Assumed）會把折價全部拿掉（高估：與上述現行 P/S 比值矛盾）。兩個讀數的加權目標價：全公司相對倍數 "&TEXT(Val!B{VR["tp"]},"#,##0")&"、兩組皆 1.00 "&TEXT(Sens!D{SE_ROW_OF["@rel_one"]},"#,##0")&"、僅 Game 1.00 "&TEXT(Sens!D{SE_ROW_OF["@rel_one_game"]},"#,##0")&"（見 Sens）；證據分不出分部的真實相對倍數（資料性質：分部無市值），結論只能停在區間。(3) 買進的成立條件：加權目標價 ≥ "&TEXT({I("px")}*1.25,"#,##0.0")&" 日圓（現價 × 1.25；等於 Comparable "&TEXT(({I("px")}*1.25-Val!B{VR["tp"]})*2/Val!B{VR["tpcomp"]},"+0.0%;-0.0%")&" 或 DCF "&TEXT(({I("px")}*1.25-Val!B{VR["tp"]})*2/Val!B{VR["tpdcf"]},"+0.0%;-0.0%")&"）。區間穩健性（Sens 共 "&COUNTA(Sens!$J${SE_ROWS[0]}:$J${SE_ROWS[-1]})&" 案）：中立 "&COUNTIF(Sens!$J${SE_ROWS[0]}:$J${SE_ROWS[-1]},"中立")&"、買進 "&COUNTIF(Sens!$J${SE_ROWS[0]}:$J${SE_ROWS[-1]},"買進")&"、強力買進 "&COUNTIF(Sens!$J${SE_ROWS[0]}:$J${SE_ROWS[-1]},"強力買進")&"、低於中立 "&(COUNTIF(Sens!$J${SE_ROWS[0]}:$J${SE_ROWS[-1]},"放空")+COUNTIF(Sens!$J${SE_ROWS[0]}:$J${SE_ROWS[-1]},"強力放空")+COUNTIF(Sens!$J${SE_ROWS[0]}:$J${SE_ROWS[-1]},"收支不足"))&"。分部相對倍數基準取全公司歷史相對倍數、1.00 只列 Sens，這與工作單第 7 節字面（取不到分部序列者用 1.00）不同，經主串同意。 (4) 重判觸發：取得分部市值或分部層級倍數；相對倍數納入電通；FY2027 第 1 季分部實績。"')
put(RD, "A13", f'="情境分化依據：A／B／C 只在四個 AI 驅動分化——搜尋查詢分流占比（A "&TEXT({I("div_A")},"0%")&"／B "&TEXT({I("div_B")},"0%")&"／C "&TEXT({I("div_C")},"0%")&"，Assumed）、AI 優化帶動預算增幅（"&TEXT({I("lift_A")},"0.0%")&"／"&TEXT({I("lift_B")},"0.0%")&"／"&TEXT({I("lift_C")},"0.0%")&"）、被分流廣告由聊天介面廣告回收比例（"&TEXT({I("cap_A")},"0%")&"／"&TEXT({I("cap_B")},"0%")&"／"&TEXT({I("cap_C")},"0%")&"）、遊戲開發成本節省（"&TEXT({I("gsv_A")},"0.0%")&"／"&TEXT({I("gsv_B")},"0.0%")&"／"&TEXT({I("gsv_C")},"0.0%")&"）。依據：公司只揭露自建 AI 代理與開始販售 ChatGPT 廣告，無量化 AI 營收，無 token 量或代理任務量揭露；分化幅度為判斷，不是觀測值。其他分部成長三情境相同。"')
put(RD, "A14", f'="與標準規格的偏離：(1) 永續成長率用 "&TEXT({I("g_tv")},"0.0%")&"（標準預設 3%），因日本名目成長與 JGB 10 年期 "&TEXT({I("rf")},"0.00%")&" 下 3% 偏高；(2) β "&TEXT({I("beta")},"0.00")&" 為 StockAnalysis 0.64 與 Investing.com 0.68 平均後的 Blume 調整；低 β 使 WACC 偏低（"&TEXT(Val!B{VR["wacc"]},"0.00%")&"），DCF 偏高，已在 Sens 列 β 高案 1.1；(3) 資產負債表取 2026-09-30，現價取 "&TEXT({I("px_date")},"yyyy-mm-dd")&"；(4) 非控制權益：DCF 腿扣整個股權價值（含淨現金與投資證券）的 "&TEXT({I("nci_ev")},"0%")&"（Derived；DCF 折的是 100% 合併現金流，分給少數股東的淨利比例就是要扣的比例）；P/S 主腿不扣（市值口徑只含母公司股東）；(5) 同業倍數為 Analogy，不含日本廣告代理（電通現行 P/S 只作對照，見 Val 頁 0.9）；rel_mult 取自 relmult_hist JSON 兩組（Media、Game）的 P/S／PSG 幾何平均，是全公司歷史相對倍數，不是分部自己的相對倍數（分部沒有市值，見資料夾 README 判準）；(6) 現金已扣 12-21 發放的期末股利 10.1 十億日圓；含代收廣告款相關資金（應付帳款 100.8 十億日圓），淨現金可能高估；(7) 股數：封面發行股數 − 庫藏 ＋ 新株予約權（FY2026 平均庫藏股法值）；轉換公司債在 DCF 逐情境判斷（每股價值高於轉換價 1,507 日圓就視為轉換），現價口徑與同業比較仍當債務；(8) 淨債務不含營業租賃（最低付款 35.1 十億日圓，不計入）；(9) 投資有價證券帳面 45.6 十億日圓以 50% 計入 DCF 股權價值（Assumed）。"')
put(RD, "A15", "不適用：Tokenomics 自用 AI 讀法 2 與 Wattonomics 對照（CyberAgent 不自建算力，只向模型商購買推論，推論成本讀 Tokenomics 快照的市場價名稱）；三層協調（Coord 頁、C0、兩讀數）：非 Siliconomics 覆蓋。")
put(RD, "A16", "已知限制（未找到）：廣告搜尋占比與媒體類別拆分、廣告分部毛利率、token 量與代理任務量、FY2027 營收與 EPS 共識、最近四季分部 EBITDA、第二來源現價與 β、博報堂 P/S、FY2024 分部的公司原表數字（回推值）、新株予約權履約價、J-ESOP 信託股（見 data/research_cyberagent.md 第 9 節）。")
put(RD, "A17", "共通必修 G2 落實：(1) 每任務 token 無公司揭露可校準，維持 Assumed／Analogy 並標明。(2) 價格高案標上界，另列路由組合案例。(3) 分部營業利益率基準持平於 FY2026 實績，收斂只在 Sens。(4) 股數以封面為主來源。(5) 淨債務含轉換公司債（價外）；現金口徑見 A14(6)。(6) 非控制權益：DCF 腿扣一次、P/S 主腿不扣（v0.3）。(7) 預測不含特別損益與已公告但未執行的 12 十億日圓回購（中性）。")
put(RD, "A18", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", BOLD)
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"]):
    put(RD, f"{L(j+1)}19", h, BOLD, HDR)
MAP = [("In→PL", "廣告基礎成長、搜尋占比、分流占比", "広告營收（基礎＋侵蝕＋回收＋增幅）", "分流↑→廣告營收↓；回收↑→營收↑"),
       ("In→PL", "AI 優化預算增幅", "広告營收增量", "增幅↑→營收↑"),
       ("In→PL", "遊戲成長、AI 開發成本節省", "ゲーム營收與營業利益", "節省↑→營業利益↑（營收不變）"),
       ("In→PL", "員工數、任務數、token 數與價格（Tokenomics）、匯率", "推論成本", "用量↑或單價↑→成本↑，計入營業成本"),
       ("PL→DCF", "營業利益、折舊、資本支出、營運資金", "FCFF 與現值", "FCFF＝NOPAT＋折舊−資本支出−營運資金增加"),
       ("DCF／PL→Val", "WACC、永續成長率、同業 P/S、rel_mult", "DCF 目標價、Comparable 目標價、加權目標價", "兩法依權重加權；評等依上檔空間與收支關卡"),
       ("Val→Sens", "每個有區間的輸入", "加權目標價相對基準", "一次改一個輸入，整本重算")]
for i_, rowv in enumerate(MAP):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{20+i_}", v)
put(RD, "A28", "市場資料日期、失效條件與風險登錄", BOLD)
put(RD, "A29", f'="市場資料日期：現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤（Yahoo Finance 日線，單一來源）；JGB 10 年 "&TEXT({I("rf")},"0.000%")&"（日本財務省，"&TEXT({I("rf_date")},"yyyy-mm-dd")&"，"&Val!C{VR["o_rf"]}&"）；共識目標價 "&TEXT({I("cons_date")},"yyyy-mm-dd")&"（"&Val!C{VR["o_cons"]}&"）；同業倍數資料日最舊 "&TEXT(Val!B{VR["o_peer"]},"yyyy-mm-dd")&"（"&Val!C{VR["o_peer"]}&"）。"')
put(RD, "A30", "主要失效條件", BOLD)
put(RD, "A31", "(1) 廣告分部營業利益率持續低於 3%（AI 投資吃利益）或廣告分部營收年增轉負。(2) 遊戲新作命中率低於預期（FY2027 新作僅 1 款），遊戲分部營業利益率偏離 21.6% 基準。(3) 公司取得大型 AI 計費營收揭露，與 Assumed 區間顯著不同。(4) 同業 P/S 更新或補入日本廣告代理後兩組 rel_mult 與中位 P/S 變動；取得分部市值或分部層級的歷史倍數（取代全公司相對倍數）。(5) 已公告回購執行。")
put(RD, "A32", "風險登錄", BOLD)
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"]):
    put(RD, f"{L(j+1)}33", h, BOLD, HDR)
RISKS = [("AI 代理繞過搜尋廣告（ChatGPT、Gemini）", "是（情境分流與回收）", "公司已開始販售 ChatGPT 廣告（無金額）", "廣告分部營收年增、營業利益率"),
         ("遊戲命中率與單一作品集中", "是（遊戲成長範圍 −8% 到 +20%）", "遊戲分部營業利益占全公司分部利益逾六成", "新作上市與 Q4 單季遊戲營收"),
         ("推論成本上升", "是", "讀 Tokenomics 市場價；高案 Sol 級；絕對金額小", "廣告員工數與代理任務量"),
         ("ABEMA 轉盈持續性", "否（Media&IP 利益率持平）", "FY2026 Media&IP 營業利益 14.8 十億日圓（含一次性）", "ABEMA 營收與分部營業利益"),
         ("匯率", "只影響推論成本", "收入皆日圓（遊戲海外占 28%，未建模匯率）", "USD／JPY")]
for i_, rowv in enumerate(RISKS):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{34+i_}", v)
put(RD, "A42", f'="合理性關卡診斷（G3 第 3 條）：DCF 目標價 ÷ 現價 "&TEXT(Val!B{VR["z_dcf"]},"0.00")&"（"&Val!C{VR["z_dcf"]}&"）、三情境最小 EV "&TEXT(Val!B{VR["z_ev"]},"#,##0")&" 十億日圓（"&Val!C{VR["z_ev"]}&"）、投資建議 "&Val!B{VR["rec"]}&"（"&Val!C{VR["z_rec"]}&"）、FY2027E 營收對指引差距 "&TEXT(Val!B{VR["z_rev"]},"+0.0%;-0.0%")&"（"&Val!C{VR["z_rev"]}&"）、FY2027E 營業利益對指引差距 "&TEXT(Val!B{VR["z_ebt"]},"+0.0%;-0.0%")&"（"&Val!C{VR["z_ebt"]}&"）。診斷：v0.3 起 FY2027 採公司預想的營業利益率，剩下的差距來自模型營收較低；FY2028 起回到 FY2026 分部利益率是判斷，公司沒有說明減益原因。模型營收對指引 "&TEXT(Val!B{VR["z_rev"]},"+0.0%;-0.0%")&"、營業利益 "&TEXT(Val!B{VR["z_ebt"]},"+0.0%;-0.0%")&"，即模型營業利益率 "&TEXT(Recon!C{RCR["oi"]}/Recon!C{RCR["rev"]},"0.0%")&" 對公司預想 "&TEXT(Recon!D{RCR["oi"]}/Recon!D{RCR["rev"]},"0.0%")&"。公司初期指引過去低於實績（FY2026 初期 50–60 對實績 77.2；FY2025 初期約 42 對實績 71.7，取自第三方簡報轉載，一點未回原檔）；FY2025 的上修公開報導歸因於兩款新作命中（gamebiz），FY2027 新作只有 1 款，不能直接外推。DCF 與 Comparable 的落差見 A41。"')
put(RD, "A43", f'="相對倍數（G5 第 1 條）：Media 組 rel_mult "&TEXT({I("rel_media")},"0.000")&"（P/S 與 PSG 讀數 "&TEXT(Peers!B{RM0+1},"0.000")&"／"&TEXT(Peers!C{RM0+1},"0.000")&" 的幾何平均；差異 "&TEXT(Peers!E{RM0+1},"0%")&"；有效點 P/S "&TEXT(Peers!N{RM0+1},"0")&"、PSG "&TEXT(Peers!O{RM0+1},"0")&"）、Game 組 rel_mult "&TEXT({I("rel_game")},"0.000")&"（讀數 "&TEXT(Peers!B{RM0+2},"0.000")&"／"&TEXT(Peers!C{RM0+2},"0.000")&"；差異 "&TEXT(Peers!E{RM0+2},"0%")&"；有效點 "&TEXT(Peers!N{RM0+2},"0")&"／"&TEXT(Peers!O{RM0+2},"0")&"）；同業中位 P/S Media 組 "&TEXT({I("psm_media")},"0.00")&"、Game 組 "&TEXT({I("psm_game")},"0.00")&"。分部沒有自己的市值，取不到分部歷史序列，基準取全公司歷史相對倍數（判準見資料夾 README）；Sens 案例：分部相對倍數 1.00（兩組、僅 Game、僅 Media）、原單一 P/S 讀數、只用 P/S、只用 PSG、sens.low、sens.high、同業 P/S 改資料庫最近一季。"')
put(RD, "A40", "工作表：README／In／Q／PL／DCF／Val／Peers／RevDCF／Recon／Sens／Sources。成品 dist/20261224_CyberAgent個股模型_v0.3.xlsx 與 .html。")
put(RD, "A41", f'="DCF 與 Comparable 落差歸因（情境 B）：Comparable（分部 P/S 加總）"&TEXT(Val!C{VR["pm_ps"]},"#,##0.0")&" − DCF "&TEXT(Val!C{VR["dcf12"]},"#,##0.0")&" ＝ "&TEXT(Val!B{VR["g_tot"]},"+#,##0.0;-#,##0.0")&" 日圓／股：倍數 "&TEXT(Val!B{VR["g_mult"]},"+#,##0.0;-#,##0.0")&"、槓桿 "&TEXT(Val!B{VR["g_lev"]},"+#,##0.0;-#,##0.0")&"、時點 "&TEXT(Val!B{VR["g_time"]},"+#,##0.0;-#,##0.0")&"、股票薪酬 0（兩法都當成本）。DCF 隱含 P/S "&TEXT(Val!B{VR["g_imp"]},"0.00")&" 倍，主腿採用 "&TEXT(Val!B{VR["g_sum"]},"0.00")&" 倍（現行 "&TEXT(Val!B{VR["c_ps"]},"0.00")&" 倍）。主因是倍數：分部加總後的主腿倍數低於 DCF 隱含倍數，而 DCF 由低 WACC 與永續價值（占 EV "&TEXT(Val!C{VR["tvsh"]},"0%")&"）推出較高價值。"')
put(RD, "A44", "Comparable 口徑（G6，v0.2）：主腿為分部 P/S 加總（Media&IP 與インターネット広告用 Media 組同業、ゲーム用 Game 組同業；投資育成與分部間消除按三營運分部營收加權平均倍數），與 P/S／PSG 相對值同口徑。本版不列 EV／EBITDA 分部加總對照列：未取得同業 EBITDA 與本公司最近四季分部 EBITDA 率，不以猜測填入。")
put(RD, "A45", "未納入模型的公告事項：已公告 12 十億日圓自家股回購（2026-11-12 至 2027-01-29，尚未執行）；FY2027 新作僅 1 款。")
for rr_ in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 14, 15, 16, 17, 29, 31, 41, 42, 43, 44):
    RD[f"A{rr_}"].alignment = Alignment(wrap_text=True, vertical="top")
RD.column_dimensions["A"].width = 120
RD.column_dimensions["B"].width = 36; RD.column_dimensions["C"].width = 36; RD.column_dimensions["D"].width = 36

SO = S["Sources"]
put(SO, "A1", "Sources — 來源與版本", BOLD)
for i_, (a, b_) in enumerate([("事實總帳", "data/facts_cyberagent.csv、data/research_cyberagent.md"), ("Tokenomics 快照", f"data/tokenomics_snapshot_v22.0.json（{TKV}；import_tokenomics.py --check 通過）"),
                              ("官方報告", "CyberAgent 決算短信 FY2026（2026-11-11，TDnet 原檔與 irbank XBRL 轉載）、有價證券報告書 FY2026（2026-12-18）與 FY2025（EDINET）、公司 IR 5-Year 頁；URL 見 facts_cyberagent.csv 出處欄"),
                              ("現價、匯率與 JGB", f"software_ai/data/px/{PXF}（Yahoo Finance 日線，{PXDATE.isoformat()}）、software_ai/data/market_params_{PX.DATE}.json（JP：日本財務省 jgbcme.csv，{RFDATE.isoformat()}）"), ("同業倍數", f"software_ai/data/relmult_hist/out/{PPF}（Peers 頁逐列資料日）；歷史相對倍數 software_ai/data/relmult_hist/out/cyberagent.json（方法 {RM_METHOD}；companies.d/cyberagent.json 的 Media、Game 兩組）"),
                              ("共識", "stockanalysis.com 統計頁（2026-10-22，財報前，過期）")]):
    put(SO, f"A{3+i_}", a); put(SO, f"B{3+i_}", b_)

# 公式字串常值長度（Excel 限制 255）：超過 250 者以 & 切段
_LIT = re.compile(r'"((?:[^"]|"")*)"')


def _split_lit(m):
    t = m.group(1)
    if len(t) <= 240:
        return m.group(0)
    parts = []
    i = 0
    while i < len(t):
        j = min(i + 200, len(t))
        while j < len(t) and t[j - 1] == '"' and t[j:j + 1] == '"':
            j += 1
        parts.append(t[i:j]); i = j
    return "&".join(f'"{p}"' for p in parts)


for ws_ in wb.worksheets:
    for row_ in ws_.iter_rows():
        for c_ in row_:
            if isinstance(c_.value, str) and c_.value.startswith("="):
                c_.value = _LIT.sub(_split_lit, c_.value)

ROWMAP = {"IN": INR, "PR": PR, "IX": IX, "RID": RID, "VR": VR, "RVR": RVR, "RCR": RCR, "DR": DR, "SE_ROWS": SE_ROWS, "SE_BASE": SE_BASE, "SE_STALE": SE_STALE, "SE_STATUS": SE_STATUS,
          "SE_BID": SE_BID, "SE_END": SE_END, "SE_TORN": SE_TORN, "STDH": STDH, "STD_NOTE": STD_NOTE, "PLSUM": PLSUM, "HR": HR, "SCN_ROWS": SCN_ROWS, "SE_FP": SE_FP, "BUILD_ID": BUILD_ID, "PEERS_N": len(PSROWS),
          "PE_MED": PE_MED, "RM0": RM0, "SENS_DEF": [(k, s_, str(v)) for k, s_, v, _ in SENS_DEF], "IN_LAST": IN_LAST}
if os.environ.get("ROWMAP"):
    json.dump(ROWMAP, open(os.environ["ROWMAP"], "w", encoding="utf-8"), ensure_ascii=False, indent=1)
wb.save(OUT)
print("saved", OUT, BUILD_ID)
