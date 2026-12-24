# SpaceX（Nasdaq: SPCX，含 xAI）個股模型 v0.2.1：命題模組＋官方營收分部 → 損益表（docs/plan/個股模型原則_命題加營收分部.md）
# 工作單：spacex/docs/workorders/20261030_SpaceX_v0.2.1_一致性小修.md；20261030_SpaceX_v0.2_原文換版與法說指引.md（v0.1：20261030_SpaceX_v0.1_個股模型.md）
# v0.2：424B4／2026Q2 10-Q 原文換版（facts_v02.py）、2026Q3 法說指引（G1 Q4 資本支出與年底 GW 入基準；G3 FY2027–28 pace 改用指引年化）、
#       v0.1 遺留兩處小修（SOTP 自用 AI 營運成本、SOTP 融資租賃重扣）。環境變數 SPCX_STAGE＝0–6 只供目標價歸因瀑布逐項套用（預設全部套用）。
# 架構範本：alphabet/build_alphabet.py（Alphabet v0.3.2）；SI 算力命題參考 OpenAI v0.6.4（MW 錨定）與 CoreWeave（算力出租）。
# 用法：python3 spacex/build_spacex.py raw.xlsx [--sens sens.json] [--set 鍵=值 …]；再以 LibreOffice headless 重算（spacex/make_v02.sh 一次跑完）。
# 金額：十億美元（US$B）；每股：美元；股數：十億股；GW＝IT 口徑名目算力（nameplate compute，不乘 PUE）。日曆年＝會計年度。
# 欄位（模型頁共用）：C FY2025（424B4 原文）、D 9M25A、E 9M26A（內部鍵 "1H"）、F Q4 26E（"2H"）、G FY2026E（＝E＋F）、H–M FY2027–FY2032。評價日 2026-09-30。
import sys, os, re, json, argparse
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ap = argparse.ArgumentParser()
ap.add_argument("out")
ap.add_argument("--sens", help="敏感度重算結果（make_v02.sh 產生）；省略時 Sens 頁結果欄留空")
ap.add_argument("--set", action="append", default=[], help="覆寫 In 頁輸入：鍵=值（敏感度重算用）")
A = ap.parse_args()
OVR = {}
for s in A.set:
    k, v = s.split("=", 1); OVR[k] = float(v)

BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7"); KEY = PatternFill("solid", fgColor="FFF2CC"); SUB = PatternFill("solid", fgColor="E2EFDA")
wb = openpyxl.Workbook()

FD = json.load(open(os.path.join(HERE, "data", "spacex_facts_2026q3.json"), encoding="utf-8"))
F = {it["id"]: it for it in FD["items"]}
FD2 = json.load(open(os.path.join(HERE, "data", "spacex_facts_v02.json"), encoding="utf-8"))     # v0.2：424B4、2026Q2 10-Q、法說指引（同鍵以本檔為準）
F.update({it["id"]: it for it in FD2["items"]})
STAGE = int(os.environ.get("SPCX_STAGE", "99"))   # 歸因瀑布：1 讀法 2 加回小修、2 融資租賃重扣小修、3 G5 原文、4 G1 Q4 資本支出、5 G1 年底 GW、6 G3 pace（9M 占比）、7 pace 改用 Q4 拆法（二修）、8 v0.2.1 pace 季速改 ÷(1 − fin_sh)、9 v0.2.1 pace 分母改 FY2027 世代組合（預設全部）
G2C = os.path.join(HERE, "data", "g2cal_v021_20261030.json")   # v0.2.1 重解（pace 改變 FY2027 營收）
G2CAL = json.load(open(G2C, encoding="utf-8")) if (os.path.exists(G2C) and not os.environ.get("SPCX_NO_G2CAL")) else None   # G2 校準 k0（g2cal_v02.py 解出；只用於 Sens）
VER = "v0.3"
# v0.2.6（驗收報告 2026-11-09 採用項）：build_id＝版本＋建置輸入雜湊（建置腳本與 data/ 下非敏感度 json），README、Sens、HTML 三處相同（A1）
import hashlib
def _build_id():
    h = hashlib.sha256()
    for fn in sorted(["build_spacex.py", "v028_post.py"] + [os.path.join("data", f) for f in os.listdir(os.path.join(HERE, "data"))
                                             if f.endswith(".json") and not f.startswith("sens_")]):
        h.update(fn.encode()); h.update(open(os.path.join(HERE, fn), "rb").read())
    return f"spacex-{VER}-{h.hexdigest()[:10]}"
BUILD_ID = _build_id()
TKV = "v22.0"   # 外部稽核優化 W3-5（2026-11-23）：快照統一到 v22.0（v21.10 → v22.0；本模型讀的名稱值逐一相同）。v0.2.2：Tokenomics 快照 v21.7 → v21.9；v0.2.3：v21.9 → v21.10（兩次基準數值都不變）
TK = json.load(open(os.path.join(HERE, "data", f"tokenomics_snapshot_{TKV}.json"), encoding="utf-8"))
GEN = {x["code"]: x["name"] for x in TK["source"]["generations"]}
# v0.2.7（驗收 M5，B3）：同業統一為 2026-11-06 收盤、NTM 口徑（spacex/peers_v027.py 產生；舊檔 *_20261030.json 移 _待刪除/）
# v0.2.11（工作單 px1120）：同業倍數再由 11-13 近似值乘 11-20÷11-13 收盤比（spacex/px1120_peers.py）。
# v0.2.10（工作單 px1113）：同業倍數由 11-06 依收盤比例換到 2026-11-13（spacex/peers_v0210.py，近似 [Derived]）
PSI = json.load(open(os.path.join(HERE, "data", "peers_si_20261120.json"), encoding="utf-8"))
PCN = json.load(open(os.path.join(HERE, "data", "peers_connectivity_20261120.json"), encoding="utf-8"))
# 每週換價（tools/weekly_px，2026-12-18）：同業 EV 的市值部分在建置時換到最新收盤（方法同 px1120_peers.py 的分離淨負債：
# EV 新＝淨負債（不變）＋11-20 市值 × 最新收盤 ÷ 11-20 收盤；NTM EBITDA 不變）。最新收盤等於錨點時一律不動（與錨點版逐位相同）。
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "tools", "weekly_px")); import hook as _wpx  # noqa: E402
import statistics as _stat  # noqa: E402
PEER_DATE = "2026-11-20"
for _D in (PSI, PCN):
    _moved = False
    for p_ in _D["peers"]:
        _now, _dt = _wpx.latest(p_["ticker"]); _k = _wpx.ratio(p_["ticker"])
        if _k == 1.0:
            continue
        _moved = True; PEER_DATE = _dt
        _mc = p_["mcap1106"] * p_["closeNew"] / p_["refPrice1106"]          # 11-20 市值（EV 的市值部分）
        _ev = p_["evCurrent"] + _mc * (_k - 1)
        p_["ntmEvEbitdaScaled"] = round(p_["ntmEvEbitdaScaled"] * _k, 3); p_["evCurrentScaled"] = round(p_.get("evCurrentScaled", p_["evCurrent"]) * _k, 0)
        _old = p_["ntmEvEbitda"]
        p_["evCurrent"] = round(_ev, 0); p_["ntmEvEbitda"] = round(_ev / p_["ntmEbitda"], 3)
        p_["note"] = (p_.get("note") or "") + f"〔每週換價：EV 的市值部分再由 2026-11-20 收盤 {p_['closeNew']} 換到 {_dt} 收盤 {_now}（淨負債與 NTM EBITDA 不變）；倍數 {_old} → {p_['ntmEvEbitda']}〕"
        p_["closeNew"] = _now
    if _moved:
        _D["median"] = round(_stat.median(x["ntmEvEbitda"] for x in _D["peers"]), 3)
        _D["medianScaled"] = round(_stat.median(x["ntmEvEbitdaScaled"] for x in _D["peers"]), 3)
_cn = [p_["ntmEvEbitda"] for p_ in PCN["peers"]]; CN_MED = PCN["median"]; CN_LO = min(_cn); CN_HI = max(_cn)
_cn_lo_t = next(p_["ticker"] for p_ in PCN["peers"] if p_["ntmEvEbitda"] == CN_LO); _cn_hi_t = next(p_["ticker"] for p_ in PCN["peers"] if p_["ntmEvEbitda"] == CN_HI)
CONS = json.load(open(os.path.join(HERE, "data", "consensus_spcx_20261030.json"), encoding="utf-8"))


def tk(name, code=None, case="基準"):
    v = TK["items"][name]["values"]
    return v if code is None else v[GEN[code]][case]


def hdr(ws, row, labels, c0=1):
    for j, h in enumerate(labels, c0):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR


def dn(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def fv(i): return F[i]["value"]
def fb(i): return F[i]["value"] / 1000.0                       # US$M → US$B
def fs(i):
    it = F[i]
    return f"{it['source']}（{it.get('docDate', '')}；事實總帳 {i}；{it['tag'].strip('[]')}）"


YK = ["25", "m25", "1H", "2H", "26", 27, 28, 29, 30, 31, 32]
COL = dict(zip(YK, "CDEFGHIJKLM"))
YH = {"25": "FY2025A", "m25": "9M25A", "1H": "9M26A", "2H": "Q4 26E", "26": "FY2026E", 27: "FY2027E", 28: "FY2028E", 29: "FY2029E",
      30: "FY2030E", 31: "FY2031E", 32: "FY2032E"}
FC = ["2H", 27, 28, 29, 30, 31, 32]
ANN = [27, 28, 29, 30, 31, 32]
HIST = ["25", "m25", "1H"]
LEN = {p: {"1H": 0.75, "m25": 0.75, "2H": 0.25}.get(p, 1) for p in YK}
PY = {"2H": 2026, 27: 2027, 28: 2028, 29: 2029, 30: 2030, 31: 2031, 32: 2032}
def prevp(p): return {"2H": "1H", 27: "2H", 28: 27, 29: 28, 30: 29, 31: 30, 32: 31}[p]
def prevfy(p): return {27: "26", 28: 27, 29: 28, 30: 29, 31: 30, 32: 31}[p]
MODEL_HDR = ["項目", "單位"] + [YH[k] for k in YK] + ["說明"]
NOTE_C = 14


def put(ws, r, label, unit, vals, fmt="#,##0.00", note=None, bold=False, fill=None):
    ws.cell(r, 1, label); ws.cell(r, 2, unit)
    if bold: ws.cell(r, 1).font = BOLD
    for p, v in vals.items():
        c = ws[f"{COL[p]}{r}"] if p in COL else ws[f"{p}{r}"]
        c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")) and isinstance(v, (int, float)):
            c.font = BLUE
    if note: ws.cell(r, NOTE_C, note)
    if fill:
        for cc in range(1, NOTE_C + 1): ws.cell(r, cc).fill = fill


def widths(ws, a=60, b=10, mid=11, note=90, ncols=11):
    ws.column_dimensions["A"].width = a; ws.column_dimensions["B"].width = b
    for i in range(ncols): ws.column_dimensions[chr(ord("C") + i)].width = mid
    ws.column_dimensions["N"].width = note


RD = wb.active; RD.title = "README"
IN = wb.create_sheet("In"); Q = wb.create_sheet("Q"); TH = wb.create_sheet("Thesis"); SG = wb.create_sheet("Seg")
PL = wb.create_sheet("PL"); CF = wb.create_sheet("CF"); V = wb.create_sheet("Val"); RC = wb.create_sheet("Recon")
SE = wb.create_sheet("Sens"); SO = wb.create_sheet("Sources")

# =====================================================================================================
# In：輸入（一列一鍵；E＝基準，D／F＝敏感度低／高，只用於 Sens 頁）
IN["A1"] = ("In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁、不進目標價；情境 A／B／C 的驅動見本頁最後一節「情境驅動對照」）。"
            "金額 US$B；每股 US$；股數十億股；GW＝IT 口徑名目算力（不乘 PUE）。標記：Verified／Interested-party／Analogy／Assumed／Derived（Analogy、Assumed 一律給低／高區間）")
IN["A2"] = ("事實來源：spacex/data/spacex_facts_2026q3.json（10-Q 2026Q3 與 Q3／Q2 財報新聞稿兩讀核對）＋spacex/data/spacex_facts_v02.json（v0.2：424B4 FY2025／FY2024 原文、2026Q2 10-Q 附註、"
            "2026Q2／Q3 法說指引〔逐字稿未入庫，只存數字與短句〕）；"
            f"Tokenomics {TKV} 快照 spacex/data/tokenomics_snapshot_{TKV}.json（v0.2.2 由 v21.7 換入 v21.9、v0.2.3 換 v21.10、外部稽核優化 W3-5〔2026-11-23〕換 v22.0，基準數值不變）。黃底＝判斷題（Andy 可改；報告「待 Project 判斷」逐條列出預設）")
hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "說明", "來源誘因（Interested-party 列；混合來源列寫其他欄位）"])
ROWS = []
def sec(t): ROWS.append(("sec", t))
def inp(key, item, unit, lo, base, hi, tag, src, note="", judg=False):
    ROWS.append((key, item, unit, lo, base, hi, tag, src, note, judg))

FQ = "mag/extract/docs/2026Q3/spacex_2026Q3_10-Q.pdf"
sec("A. 現價、股數與資產負債（評價日 2026-09-30；10-Q 2026Q3）")
inp("px", "現價（2026-11-20 收盤）", "US$", None, 127.79, None, "Verified",
    "工作單 px1120；Yahoo Finance 日線收盤 2026-11-20（markets/invest_map/data/closes_20261109_20261120.csv）SPCX 127.79；v0.2.10 為 2026-11-13 收盤 139.11",
    "v0.2.5～v0.2.9 為 2026-11-05 收盤 123.62（Yahoo Finance、Benzinga 兩來源差 0.03%，docs/reports/20261105_收盤價_個股換價來源.md）；v0.2.4 為 2026-10-29 收盤 143.89")
inp("px_val", "評價日股價（2026-09-30 收盤；WACC 權益權重用）", "US$", None, 150.86, None, "Derived",
    "Digrin SPCX 月線 https://www.digrin.com/stocks/detail/SPCX/price（2026 年 9 月收盤 150.86；2026-10-30 讀取）",
    "單一來源（第二來源未取得：StockAnalysis 歷史頁逾時）；只影響 WACC 權重，負債占比 < 2%，對目標價影響極小")
inp("sh_out", "流通股數（10-Q 封面 2026-10-15，A＋B 股）", "十億股", None, fv("sh.out.AB.20261015") / 1000, None, "Verified", fs("sh.out.AB.20261015"),
    "A 8,246.5M＋B 5,334.5M；v0.2.7 起評價股數另加 RSU 與選擇權庫藏股法淨股數（dil_base）")
inp("sh_dil_9m", "9M26 稀釋加權股數", "十億股", None, fv("is.shDil.9m2026") / 1000, None, "Verified", fs("is.shDil.9m2026"), "IPO 在 2026-06，加權股數低於期末")
inp("dil_perf", "潛在稀釋：績效／市場條件獎酬（未計入稀釋股數）", "十億股", None, fv("sh.perfAwards.20260930") / 1000, None, "Verified", fs("sh.perfAwards.20260930"), "受獎人未見原文；Sens 用")
inp("dil_opt", "潛在稀釋：選擇權", "十億股", None, fv("sh.options.20260930") / 1000, None, "Verified", fs("sh.options.20260930"), "Sens 用")
inp("dil_rsu", "潛在稀釋：RSU", "十億股", None, fv("sh.rsu.20260930") / 1000, None, "Verified", fs("sh.rsu.20260930"), "Sens 用")
inp("dil_echo", "潛在稀釋：EchoStar 頻譜交割發行 A 股（約）", "十億股", None, fv("spectrum.echostar.shares") / 1000, None, "Verified", fs("spectrum.echostar.shares"), "固定每股 42.40；預計 2027-11-30 交割；Sens 用")
# v0.2.7（驗收 M7，J1 選 b；Andy 2026-11-09 確認）：RSU 與選擇權（庫藏股法）進基準；績效獎酬與 EchoStar 股份仍只作 Sens。
# Cursor 收購授予的選擇權 65M 與 RSU 28M：DCF 股數不計（成本已以 sbc_cur_left 在預測期扣除）；分部加總股數計入（調整後 EBITDA 不含股權報酬；獨立核對 11-09）
Q10 = "mag/extract/docs/2026Q3/spacex_2026Q3_10-Q.pdf"; P424 = "mag/extract/docs/2026Q3/spacex_424B4.pdf"
inp("opt_cla", "流通選擇權：A 股", "十億股", None, 0.158, None, "Verified", f"{Q10} 附註 12 保留股數表：「Outstanding stock options 158 350 —」（A 158M、B 350M）")
inp("opt_clb", "流通選擇權：B 股", "十億股", None, 0.350, None, "Verified", f"{Q10} 附註 12 保留股數表（同上）")
inp("opt_cur", "其中：Cursor／Mesh 收購授予的選擇權（A 股；履約價 1.49）", "十億股", None, 0.065, None, "Verified", f"{Q10} 附註 12 Acquisitions 段：「granted 65 million options with a weighted average exercise price of $1.49」",
    "DCF 股數不計（成本已在 sbc_cur_left 扣除）；分部加總股數計入（dil_cur_net）")
inp("rsu_cur", "其中：Cursor／Mesh 收購授予的 RSU", "十億股", None, 0.028, None, "Verified", f"{Q10} 附註 12 Acquisitions 段：「28 million RSUs」", "同上")
inp("optk_cla", "A 股選擇權加權履約價（扣除收購授予部分）", "US$", None, 27.65, None, "Derived",
    f"{P424} 不含項目清單：2026-03-31 流通選擇權 A 股加權履約價 27.65（之後的行使、沒收未改變加權值的揭露；以 3-31 值近似 9-30）", "庫藏股法用；誤差對淨股數影響小（深度價內）")
inp("optk_clb", "B 股選擇權加權履約價", "US$", None, 8.22, None, "Derived", f"{P424} 不含項目清單：2026-03-31 流通選擇權 B 股加權履約價 8.22（同上近似）")
inp("dil_cur_net", "收購授予的 RSU 與選擇權（庫藏股法）淨股數：只計入分部加總股數", "十億股", None, "=rsu_cur+opt_cur*MAX(0,1-1.49/px)", None, "Derived",
    "獨立核對 11-09：排除只在 DCF 成立（DCF 以 NOPAT 扣股權報酬，sbc_cur_left 在預測期扣除）；分部加總用調整後 EBITDA（不含股權報酬），須計入股數",
    "sbc_cur_left 22.159 不能逐筆對應這 93M 股（以交割價 141.29 估約 13.0，另含 RSA 等）；收購前服務的替代獎酬 4.181 進收購對價、不在 sbc_cur_left")
inp("dil_inc", "評價股數計入 RSU 與選擇權（庫藏股法）（1＝是，基準；Sens 低＝0）", "x", 0, 1, None, "Assumed", "Andy 2026-11-09 確認採用規劃書 J1 選項 b",
    "0＝回到 v0.2.6 口徑（潛在稀釋全不進基準）", judg=True)
inp("dil_base", "基準計入的稀釋股數＝(RSU − 收購授予 RSU)＋(A 股選擇權 − 收購授予) × (1 − 履約價 ÷ 現價)＋B 股選擇權 × (1 − 履約價 ÷ 現價)", "十億股", None,
    "=(dil_rsu-rsu_cur)+(opt_cla-opt_cur)*MAX(0,1-optk_cla/px)+opt_clb*MAX(0,1-optk_clb/px)", None, "Derived", "庫藏股法（行使價款按現價買回）；RSU 全額、未扣沒收率（沒收率未揭露）",
    "現價 123.62 時約 0.513（＋3.8%）")
inp("dil_x", "評價股數加入全部潛在稀釋（1＝是；Sens 用）", "x", None, 0, 1, "Assumed", "審查第 6 條：績效獎酬與 EchoStar 股份只列 Sens；高＝四項全額（約 2.24B 股，＋16.5%，取代基準的庫藏股法淨股數）",
    "EchoStar 股份不單獨進基準：頻譜按成本、價值中性（兩邊都不計），且預計 2027-11-30 交割，晚於目標日", judg=True)
inp("cash_0", "現金＋有價證券（2026-09-30）", "US$B", None, round(fb("bs.cash.20260930") + fb("bs.mktSec.20260930"), 3), None, "Verified",
    "10-Q 資產負債表：現金 51.294＋有價證券 38.561（事實總帳 bs.cash.20260930、bs.mktSec.20260930）", "6-30 為 100.009")
inp("cash_ye25", "現金＋有價證券（2025-12-31）", "US$B", None, round(fb("bs.cash.20251231") + fb("bs.mktSec.20251231"), 3), None, "Verified",
    "10-Q 資產負債表比較欄（事實總帳 bs.cash.20251231、bs.mktSec.20251231）")
inp("debt_0", "債務本金（2026-09-30；含失敗售後租回 12.897）", "US$B", None, fb("debt.totalDebt.principal.20260930"), None, "Verified", fs("debt.totalDebt.principal.20260930"),
    "SpaceX Notes 25.000＋其他融資 12.979（其中 Valor 失敗售後租回 12.897）＋X 票據 0.027")
inp("debt_ye25", "債務本金（2025-12-31）", "US$B", None, fb("debt.totalDebt.principal.20251231"), None, "Verified", fs("debt.totalDebt.principal.20251231"))
inp("slb_0", "其中：Valor 失敗售後租回債務（2026-09-30）", "US$B", None, fb("debt.failedSLB.total.20260930"), None, "Verified",
    "10-Q 附註 9、附註 17：直接寫明為 Valor Transactions（失敗售後租回；審查第 1 條），流動 2.181、非流動 10.716（原文合計列，單一事實總帳值 debt.failedSLB.total.20260930）", "關係人（董事 Antonio Gracias）；利息 2026Q3 0.351")
inp("fin_lease", "融資租賃負債（2026-09-30）", "US$B", None, fb("debt.finLease.principal.20260930"), None, "Verified", fs("debt.finLease.principal.20260930"), "計入 WACC 負債與淨負債")
inp("btc", "數位資產（比特幣 18,712 枚，2026-09-30 帳面）", "US$B", None, fb("bs.digital.20260930"), None, "Verified", fs("bs.digital.20260930"), "評價時加入（類現金持有）")
inp("inv_nop", "非營業投資（2026-09-30：長期債券 0.297＋未合併關聯企業權益法投資 0.653）", "US$B", None, fb("inv.nonOp.20260930"), None, "Verified",
    "10-Q 附註 7（Other assets 內 Long-term government securities 283＋corporate debt securities 14，公允價值）、附註 8（equity method investments 653，含 The Boring Company 公允價值選擇權）；事實總帳 inv.nonOp.20260930",
    "v0.2.13（Gemini G-A01 第 20 批 A01-spacex-01）：個股 DCF 標準規格 v1.1.3 第 3a 節非營業權益投資計入；權益法投資非上市，帳面不等於可變現價值；受限現金不計")
inp("legal", "訴訟準備（類債）", "US$B", None, fb("legal.accrual"), None, "Verified", fs("legal.accrual"))

sec("B. 折現率與目標價規則")
inp("rf", "無風險利率（10 年美債，2026-10-27）", "%", None, 0.0499, None, "Verified",
    "美國財政部每日殖利率曲線 10 Yr https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610（Alphabet v0.3.2 同值，2026-10-29 讀取）")
inp("beta", "β（2026-06 上市，歷史不足；判斷）", "x", 1.1, 1.3, 1.6, "Assumed",
    "判斷：上市僅約 4 個月，無 3–5 年月資料 β；以高成長、高資本支出的大型科技股區間 1.1–1.6 取 1.3（Alphabet Blume 調整後 1.19 為下緣對照）", "Sens：1.1／1.6", judg=True)
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "同 Alphabet v0.3.2（S9）")
inp("kd", "稅前債務成本（SpaceX Notes 有效利率）", "%", None, F["debt.spacexNotes.eir"]["value"] / 100, None, "Verified", fs("debt.spacexNotes.eir"), "五批加權票面 5.855%；有效 6.072%")
inp("tax_w", "WACC 用稅率（美國聯邦法定）", "%", None, 0.21, None, "Assumed", "淨營業虧損抵減期間實際稅盾低於法定；負債占比 < 2%，影響極小")
inp("wacc_adj", "WACC 調整（Sens 格：±1pt）", "%", -0.01, 0.0, 0.01, "Assumed", "Sens 用")
inp("g_tv", "永續成長率（FY2032 後）", "%", 0.02, 0.03, 0.04, "Assumed", "同 Alphabet v0.3.2（S9）", judg=True)
inp("ronic_sp", "永續期新投資報酬率 RONIC 相對 WACC 的差", "%", None, 0.0, 0.05, "Assumed", "同 Alphabet v0.3.2：RONIC＝WACC；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)", "Sens：WACC＋5pt", judg=True)
inp("mid", "期中慣例：年度現金流距年初", "年", None, 0.5, None, "Derived", "年度現金流平均發生在年中")
inp("t_val", "評價日（2026-09-30）的年份小數", "年", None, 2026.75, None, "Derived", "年度折現年數＝年度＋mid − t_val")
inp("t_q4", "Q4 26 現金流折現年數（期中）", "年", None, 0.125, None, "Derived", "2026-10-01～12-31 的中點")
inp("tp_wA", "情境權重 A", "%", None, 0.25, None, "Assumed", "工作單 S9（同 Alphabet：A 25%／B 50%／C 25%）", judg=True)
inp("tp_wB", "情境權重 B", "%", None, 0.50, None, "Assumed", "同上", judg=True)
inp("tp_wC", "情境權重 C", "%", None, 0.25, None, "Assumed", "同上", judg=True)
inp("w_dcf", "目標價中 DCF 的權重（其餘＝分部加總 SOTP）", "%", 0.3, 0.5, 0.7, "Assumed", "工作單 S9（DCF 50%＋分部加總 50%）", judg=True)
inp("t_tgt", "目標時點距評價日（2026-09-30 → 2027-12-23）", "年", None, round(449 / 365, 4), None, "Derived", "449 天 ÷ 365（現價日 2026-12-23 起 12 個月；v0.3 前為 2027-10-30，工作單 S9）")
inp("w_ntm27", "目標時點 NTM 中 FY2027 的權重", "%", None, round(8 / 365, 4), None, "Derived", "(2027-12-31 − 2027-12-23) ÷ 365＝8 天；FY2028 權重＝1 − 本值")
pt = CONS["priceTarget"]
inp("cons_tp", "市場共識目標價（平均）", "US$", pt["low"], pt["mean"], pt["high"], "Interested-party",
    f"{pt['source']} {pt['url']}（{pt['pageDate']}；{pt['nRatings']} 位分析師；data/consensus_spcx_20261030.json）", "賣方多有承銷關係，只作對照；低／高＝最低／最高目標價（只作對照，不進模型）")
inp("internal_ai_reading", "自用 AI 讀法（2＝主值：自用 AI 價值中性，計影子效益；1＝敏感度：只計成本）", "x", 1, 2, None, "Assumed",
    "原則第 7 節（Andy 2026-10-27 15:03 定案讀法 2）；工作單 S5：SI 自用 GW（＝在役 GW ×(1 − 對外出租占比)）評價日後新增者 × Tokenomics IF_HoldEcon（k＝1）",
    "營收列與分部對帳不動；Val 頁兩種讀法的目標價並列", judg=True)
inp("sbc_add", "DCF 加回股權報酬（1＝是；Sens 用）", "x", None, 0, 1, "Assumed", "同 Alphabet：股權報酬視為真實成本、不加回（含 Cursor 收購後服務期獎酬）", judg=True)
inp("tv_alt", "終值改用 FY2032 無槓桿自由現金流 ×(1＋g)（1＝是；Sens 用）", "x", None, 0, 1, "Assumed", "同 Alphabet", judg=True)

sec("C. 分部加總（SOTP）倍數（目標時點 NTM EBITDA × 同業 EV/EBITDA；Space 用 EV／營收；SI 對外出租用自身 DCF）")
# 外部稽核優化 W3-7（2026-11-23）：同業換價改為分離淨負債（EV 新＝EV 原值＋市值 ×（價格比 − 1）；淨負債不隨股價變）。原式（整個倍數 × 收盤比）結果列在來源欄與 Recon 第 7 節 H 欄對照。
for p_ in PCN["peers"]:
    inp(f"pm_conn_{p_['ticker'].lower()}", f"Connectivity 同業：{p_['name']}（{p_['ticker']}）EV／NTM EBITDA（{PEER_DATE}；分離淨負債換價）", "x", None, p_["ntmEvEbitda"], None, "Derived",
        f"MarketScreener {p_['url']}（2026-11-06 原值 {p_['ntmEvEbitda1106']}，EV {p_['evCurrent1106']:,.0f}）；{p_.get('sepMethod', '仍為整體縮放（近似）')}；EV {p_['evCurrent']:,.0f} ÷ NTM EBITDA {p_['ntmEbitda']:,.0f}（{p_['ntmNote']}）＝{p_['ntmEvEbitda']}；原式（整體縮放）對照 {p_['ntmEvEbitdaScaled']}；收盤價 closes_20261109_20261120.csv；data/peers_connectivity_20261120.json",
        p_.get("note", "") or "賣方共識 EBITDA（第三方彙整）")
for p_ in PSI["peers"]:
    inp(f"pm_si_{p_['ticker'].lower()}", f"SI 同業（AI 基礎設施／雲）：{p_['name']}（{p_['ticker']}）EV／NTM EBITDA（{PEER_DATE}；分離淨負債換價）", "x", None, p_["ntmEvEbitda"], None, "Derived",
        f"MarketScreener {p_['url']}（2026-11-06 原值 {p_['ntmEvEbitda1106']}，EV {p_['evCurrent1106']:,.0f}）；{p_.get('sepMethod', '仍為整體縮放（近似）')}；EV {p_['evCurrent']:,.0f} ÷ NTM EBITDA {p_['ntmEbitda']:,.0f}（{p_['ntmNote']}）＝{p_['ntmEvEbitda']}；原式（整體縮放）對照 {p_['ntmEvEbitdaScaled']}；收盤價 closes_20261109_20261120.csv；data/peers_si_20261120.json", p_.get("note", ""))
inp("mult_cn_adj", "Connectivity 倍數＝同業中位數 × 本係數（Sens：同業區間下緣／上緣）", "x", round(CN_LO / CN_MED, 4), 1.0, round(CN_HI / CN_MED, 4), "Derived",
    f"data/peers_connectivity_20261120.json：五家 EV／NTM EBITDA 區間 {CN_LO:.2f}（{_cn_lo_t}）–{CN_HI:.2f}（{_cn_hi_t}），中位數 {CN_MED:.2f}（分離淨負債換價；原式整體縮放為 {PCN['medianScaled']:.2f}；v0.2.10 為 11-13 口徑 {PCN['median1113']:.2f}；v0.2.9 為 2026-11-06 口徑 {PCN['median1106']:.2f}；v0.2.6 為 FY2026 口徑 7.13）", "低／高＝區間下緣／上緣 ÷ 中位數")
inp("mult_cn_pm", "Connectivity 倍數 ±30%（Starlink 成長型對照倍數無依據時的替代）", "x", 0.7, 1.0, 1.3, "Assumed",
    "10-30 chat 端指示：Starlink 成長型對照倍數無可比上市公司依據（ASTS EBITDA 為負、NM）→ ±30%", "Sens 用")
inp("mult_si_adj", "讀法 1 自用 AI 增量營運成本扣除的倍數＝SI 同業中位數 × 本係數（v0.2 起只影響讀法 1）", "x", 0.7, 1.0, 1.4, "Assumed",
    "審查第 6 條：同業樣本小（3 家、口徑不一），以中位數為基準、±30–40% 為區間；v0.2 小修 (a)：讀法 2 不再加回（無對應扣除），改為讀法 1 扣除",
    "主值（讀法 2）不受影響：Sens 兩案相對基準 0%", judg=True)
inp("evs_si", "SI 其他（Grok／Cursor／X 訂閱、資料授權、API 與廣告）EV／NTM 營收", "x", 5.0, 5.0, 8.0, "Assumed",
    "10-30 chat 端定（獨立核對建議）：殘差 EBITDA 率 16.9% 吸收 xAI 模型研發與自用機隊營運，不是業務經濟利潤率 → 改用 EV／NTM 營收，基準 5 倍、區間 5–8 倍",
    "對照：Cursor 收購對價 42.474（GAAP）約為其年化營收的 9 倍（Recon）；上市 AI 平台無可比公司（未找到）", judg=True)
inp("evs_space", "Space EV／NTM 營收", "x", 2.0, 3.0, 6.0, "Assumed",
    "工作單 S9：Space 無直接上市同業；Space 分部調整後 EBITDA 9M26 為負（Starship 開發），EBITDA 倍數不適用，改用 EV／營收（判斷）",
    "小型發射商（Rocket Lab 等）倍數未查核，不作依據（v0.2.6 依驗收 A5 刪除未查核數字）", judg=True)

sec("D. 命題模組：SI 名目算力（GW，IT 口徑）與資本支出（審查第 3 條）")
inp("gw_0", "SI 名目算力（2026-09-30）", "GW", None, fv("seg.si.kpi.gw.2026q3"), None, "Interested-party", fs("seg.si.kpi.gw.2026q3"),
    "10-Q 定義：安裝 GPU × all-in power，不含冷卻與設施負載（IT 口徑）；含對外出租、推定不含第三方雲（S6）")
inp("gw_q2", "SI 名目算力（2026-06-30）", "GW", None, fv("seg.si.kpi.gw.2026q2"), None, "Interested-party", fs("seg.si.kpi.gw.2026q2"))
if STAGE >= 3:
    inp("gw_ye25", "SI 名目算力（2025-12-31）", "GW", None, fv("seg.si.kpi.gw.fy2025"), None, "Interested-party", fs("seg.si.kpi.gw.fy2025"),
        "汰換時點用；v0.1 為內插 0.8（相同）。424B4 原文 KPI（四捨五入到 0.1 GW），不再給敏感度區間（G5）")
    inp("gw_ye24", "SI 名目算力（2024-12-31；汰換用）", "GW", None, fv("seg.si.kpi.gw.fy2024"), None, "Interested-party", fs("seg.si.kpi.gw.fy2024"),
        "v0.1 判斷 0.15（未找到）→ 424B4 原文 0.3（G5）；不再給敏感度區間")
else:
    inp("gw_ye25", "SI 名目算力（2025-12-31，內插）", "GW", 0.7, 0.8, 0.9, "Derived", "2025Q3 0.6 與 2026Q1 1.0 線性內插（年底值未揭露）", "汰換時點用")
    inp("gw_ye24", "SI 名目算力（2024-12-31；汰換用）", "GW", 0.1, 0.15, 0.25, "Assumed", "判斷：Colossus 1 首批約 10 萬顆 H100（2024-09 上線，公司與媒體自述）≈ 0.15 GW IT；2025Q2 為 0.4", "未找到：2024 年底名目算力")
GQ3 = "2026Q3 法說逐字稿（2026-10-20；Andy 提供，未入庫）第 8 頁 CFO 段"
inp("gw_ye26", "SI 名目算力 2026 年底（G1：Q3 法說指引 2.5–3 GW 中值）", "GW", fv("guide.gw.ye2026.lo"), (fv("guide.gw.ye2026.lo") + fv("guide.gw.ye2026.hi")) / 2, fv("guide.gw.ye2026.hi"),
    "Interested-party", GQ3 + "：「" + F["guide.gw.ye2026.lo"]["quote"] + "」（事實總帳 guide.gw.ye2026.*；Musk 第 3 頁同區間）",
    "取代 v0.1 推得的 2.11（Q3 季速 × 0.25）；Q4 26 新增＝本值 − gw_0。低／高＝指引下緣／上緣（Sens）", judg=True)
inp("cx_q4", "2026Q4 合併資本支出（G1：Q3 法說指引 35–40 中值）", "US$B", fv("guide.capex.2026q4.lo"), (fv("guide.capex.2026q4.lo") + fv("guide.capex.2026q4.hi")) / 2, fv("guide.capex.2026q4.hi"),
    "Interested-party", GQ3 + "：「" + F["guide.capex.2026q4.lo"]["quote"] + "」（事實總帳 guide.capex.2026q4.*）",
    "Q4 26：SI 現金資本支出＝本值 − Space − Connectivity（Seg 頁 Q4 26）；FY2027–28 pace 以同一 Q4 SI 值年化（G3 二修）。低／高同時動 Q4 與 pace", judg=True)
if STAGE < 7:
  inp("si_sh_cx", "SI 占合併資本支出（9M26）", "%", None, round(fb("seg.si.capex.9m2026") / fb("seg.total.capex.9m2026"), 4), None, "Derived",
      "10-Q 2026Q3 附註 18：9M26 SI 資本支出 39.995 ÷ 合併 48.069（G3 指定比例）", "只用於 FY2027–28 pace（G3）；Q4 26 SI 以合併指引減 Space、Connectivity 推得（隱含 SI 占比見 Thesis 頁）")
inp("mgmt_gw27", "管理層路徑：FY2027 年底名目算力＝gw27_mgmt（1＝是；G3 Sens 用）", "x", None, 0, 1, "Assumed",
    "G3：不入基準；Sens 案「管理層路徑：2027 年底 13 GW」——FY2027 新增＝13 − 2026 年底，SI 投資＝新增 GW × 每 GW 投資，資金缺口以新債補（最低現金 30）", "FY2028 起新增回到 pace 與收斂路徑", judg=True)
inp("gw27_mgmt", "管理層路徑：2027 年底名目算力（Musk：高度有信心新增 10 GW、年底約 13 GW）", "GW", None, fv("guide.gw.ye2027"), None, "Interested-party",
    "2026Q3 法說逐字稿（Andy 提供，未入庫）第 10 頁：「" + F["guide.gw.ye2027"]["quote"] + "」；第 3 頁：「" + F["guide.gw.ye2027.b"]["quote"] + "」（事實總帳 guide.gw.ye2027*）",
    "只在 mgmt_gw27＝1 時使用；20 GW 以上「機率上升」只列 Recon")
inp("ext_sh", "對外出租占比（SI S&I 營收與在役 GW 同比例；Customer B 衍生）", "%", 0.6, 0.72, 0.85, "Derived",
    "審查第 4 條：Customer B 2026Q3 占合併營收 34.5%（全屬 SI）→ 5.028 ÷ SI S&I 7.022＝71.6%（事實總帳 cust.B.rev.2026q3）；2026Q2 1.526 ÷ 2.194＝69.6%",
    "區間 0.6–0.85（審查第 4 條）；客戶 B 是否全為雲端服務屬推論；自用 GW＝在役 GW ×(1 − 本值)", judg=True)
inp("mix0_h", "評價日機隊：Hopper 錨（Colossus 1 H100／H200）", "%", None, 0.3, None, "Assumed", "判斷：Colossus 1 約 20 萬顆 Hopper（公司自述，二手）≈ 0.3–0.4 GW", "影響每 GW 持有成本的加權（k0 校準分母）")
inp("mix0_b2", "評價日機隊：GB200 錨", "%", None, 0.4, None, "Assumed", "判斷：Colossus 2 首批 GB200（2025H2–2026H1）")
inp("mix0_b3", "評價日機隊：GB300 錨", "%", None, 0.3, None, "Assumed", "判斷：Colossus 2 2026 年擴建（Q3 新聞稿：continued the buildout of COLOSSUS II）")
inp("am_27", "2027 新增中 GB300 錨占比（其餘 VR200 錨）", "%", None, 0.5, None, "Assumed", "同 Alphabet（2026 新增全為 GB300 錨；2028 起全為 VR200 錨）")
inp("selfb", "自建機房比例（不計機房資本支出的比例＝租用）", "%", 0.75, 0.9, 1.0, "Assumed", "判斷：Colossus 1／2 為自建（Memphis）；PP&E 資料中心基礎設施 6.333 偏低，可能部分租用", judg=True)
cxgw26 = tk("IF_CapexIT", "GB300") + 0.9 * tk("IF_CapexFacility", "VR200")
AM27 = 0.5   # 與 In am_27 基準相同（am_27 無敏感度區間）
cxgw27 = AM27 * tk("IF_CapexIT", "GB300") + (1 - AM27) * tk("IF_CapexIT", "VR200") + 0.9 * tk("IF_CapexFacility", "VR200")
FIN_SH = round(fb("cf.ppeFin.9m2026") / (fb("seg.si.capex.9m2026") + fb("cf.ppeFin.9m2026")), 4)   # 與 In fin_sh 相同
def _spcn_q4():
    """Q4 26 Space＋Connectivity 資本支出（與 Seg 頁 Q4 26 公式相同，以 Python 重算；只用於 pace 的敏感度低／高數值，check_v02 以重算後模型比對）"""
    rpl0 = fb("seg.space.launchSvc.9m2026") / fv("seg.space.kpi.launchCust.9m2026")
    sp = 12 * rpl0 + fb("seg.space.launchDev.9m2026") / 3 * (fv("seg.space.launchDev.9m2026") / fv("seg.space.launchDev.9m2025")) ** 0.25
    s2, s3, ar = fv("seg.conn.kpi.subs.2026q2"), fv("seg.conn.kpi.subs.2026q3"), fv("seg.conn.kpi.arpu.2026q3")
    upl = fb("seg.conn.consumer.2026q3") / ((s2 + s3) / 2 * ar / 1000 * 3)
    cn = (s3 + (2 * s3 - s2)) / 2 * ar * (1 - 0.02) ** 0.25 / 1000 * 3 * upl + fb("seg.conn.entGov.2026q3") * (fv("seg.conn.entGov.9m2026") / fv("seg.conn.entGov.9m2025")) ** 0.25
    return sp * fb("seg.space.capex.9m2026") / fb("seg.space.rev.9m2026") + cn * fb("seg.conn.capex.9m2026") / fb("seg.conn.rev.9m2026")
SPCN_Q4 = _spcn_q4()
_cxm = (fv("guide.capex.2026q4.lo") + fv("guide.capex.2026q4.hi")) / 2
def pace_of(cx):
    """v0.2.1 第 3 點：pace 的基準參考值與敏感度低／高由同一函式產生（與 In pace、si_cx_rr 的 Excel 公式同式；check_v02 以重算後模型比對）。
    STAGE ≥ 8：SI 投資季速＝(cx − Space − Connectivity) ÷ (1 − fin_sh)；STAGE ≥ 9：分母＝FY2027 新增世代組合每 GW 投資；7：二修（＋以融資取得 PP&E 季均、÷ GB300）"""
    q4c = cx - SPCN_Q4
    rr = q4c / (1 - FIN_SH) if STAGE >= 8 else q4c + fb("cf.ppeFin.9m2026") / 3
    return 4 * rr / (cxgw27 if STAGE >= 9 else cxgw26)
PACE_DEN = "cxgw27" if STAGE >= 9 else "cxgw26"
if STAGE >= 8:   # v0.2.1 第 1 點：以融資取得 PP&E 與 Q4 同法（÷(1 − fin_sh)，融資比例隨建置規模放大），不再加 9M 季均 1.307
    inp("si_cx_rr", "SI 投資季速（v0.2.1：Q4 26 SI 投資＝Q4 SI 現金資本支出〔cx_q4 − Space − Connectivity〕÷ (1 − fin_sh)）", "US$B/季", None, "=q4cash/(1-fin_sh)", None, "Derived",
        "v0.2.1（chat 端 10-30）：與 Thesis Q4 26 SI 投資同式——(37.5 − Space、Connectivity Q4 26 資本支出 3.437) ÷ (1 − 8.93%)＝37.40；以融資取得 PP&E 隨建置規模放大",
        "q4cash＝Thesis 頁 Q4 26 SI 現金資本支出；v0.2 為 q4cash＋以融資取得 PP&E 9M 季均 1.307（35.37）")
    _pnote = ("低／高＝Q4 指引 35／40 以同一式推得（build_spacex.pace_of 產生、check_v02 與重算後模型比對；只動 pace，不動 Q4；cx_q4 案兩者同動）")
elif STAGE >= 7:   # 二修（chat 端 10-30）：FY2027–28 pace 與 Q4 同一拆法——Q4 SI 現金資本支出（cx_q4 − Space − Connectivity）＋以融資取得 PP&E 季均
    inp("si_cx_rr", "SI 投資季速（G3 二修：Q4 26 SI 現金資本支出〔cx_q4 − Space − Connectivity〕＋以其他融資取得 PP&E 季均）", "US$B/季", None, "=q4cash+ppefin_9m/3", None, "Derived",
        "G3（chat 端 10-30 二修）：與 Q4 26 同一拆法——37.5 − Space、Connectivity Q4 26 資本支出 3.437＝34.063（隱含 SI 90.8%）＋以其他融資取得 PP&E 9M 3.921 ÷ 3（審查第 3 條）",
        "q4cash＝Thesis 頁 Q4 26 SI 現金資本支出；一修用 9M26 SI 占比 83.2%（31.2）、v0.1 用 2026Q3 SI 資本支出 16.444")
    _pnote = "低／高＝Q4 指引 35／40 以同一拆法（− Space、Connectivity 3.437）推得（只動 pace，不動 Q4；cx_q4 案兩者同動）"
if STAGE >= 7:
    _rr = None
    pace0 = round(pace_of(_cxm), 4)
    _plo = round(pace_of(fv("guide.capex.2026q4.lo")), 4)
    _phi = round(pace_of(fv("guide.capex.2026q4.hi")), 4)
elif STAGE >= 6:
    inp("si_cx_rr", "SI 投資季速（G3：Q4 指引中值 × SI 占比＋以其他融資取得 PP&E 季均）", "US$B/季", None, "=cx_q4*si_sh_cx+ppefin_9m/3", None, "Derived",
        "G3：37.5 × 9M26 SI 占合併資本支出 83.2%＋以其他融資取得 PP&E 9M 3.921 ÷ 3（審查第 3 條：含以融資取得之 PP&E）", "v0.1＝2026Q3 SI 資本支出 16.444＋1.307＝17.751")
    _rr = _cxm * fb("seg.si.capex.9m2026") / fb("seg.total.capex.9m2026") + fb("cf.ppeFin.9m2026") / 3
    _plo = _phi = None; _pnote = "低／高＝× 2/3／× 1.5"
else:
    inp("si_cx_rr", "SI 投資季速（2026Q3 SI 資本支出＋以其他融資取得 PP&E 季均）", "US$B/季", None, round(fb("seg.si.capex.2026q3") + fb("cf.ppeFin.9m2026") / 3, 3), None, "Derived",
        "10-Q 附註 18：2026Q3 SI 資本支出 16.444＋以其他融資取得 PP&E 9M 3.921 ÷ 3（審查第 3 條：含以融資取得之 PP&E）", "以融資取得之 PP&E 未分分部，推定全屬 SI")
    _rr = fb("seg.si.capex.2026q3") + fb("cf.ppeFin.9m2026") / 3
    _plo = _phi = None; _pnote = "低／高＝× 2/3／× 1.5"
if _rr is not None: pace0 = round(4 * _rr / cxgw26, 4)
inp("pace", "SI 名目算力每年新增（FY2027–FY2028；三情境相同）", "GW/年", _plo if _plo is not None else round(pace0 * 2 / 3, 4), f"=4*si_cx_rr/{PACE_DEN}",
    _phi if _phi is not None else round(pace0 * 1.5, 4), "Derived",
    ("審查第 3 條＋G3＋v0.2.1：SI 投資季速 × 4 ÷ FY2027 新增世代組合每 GW 投資（Thesis cxgw27：am_27 × GB300 IT＋(1 − am_27) × VR200 IT＋自建 × 機房；與 FY2027 SI 投資同一來源）"
     if STAGE >= 9 else "審查第 3 條＋G3：SI 投資季速 × 4 ÷ Tokenomics 每 GW 資本支出（GB300 錨 IT＋自建 × 機房）"),
    f"基準約 {pace0:.3f}；Q4 26 新增改由 gw_ye26 給定（G1）；{_pnote}")
inp("conv_mw", "FY2029 起新增速度收斂年數（到 FY2032 只剩 g × 期初 GW）", "年", None, 4, None, "Assumed", "同 Alphabet 修正一 F5：終值不得落在建置高峰", judg=True)
inp("fin_sh", "SI 投資中以其他融資取得（非現金）比例", "%", None, FIN_SH, None, "Derived",
    "9M26：3.921 ÷ (SI 資本支出 39.995＋3.921)", "預測期 SI 投資按本比例拆現金資本支出與融資取得；收支關卡兩者都扣（審查第 2 條）")
for code, nm in (("H100", "h"), ("GB200", "b2"), ("GB300", "b3"), ("VR200", "vr")):
    inp(f"he_{nm}", f"IF_HoldEcon｜{code}（每 MW 年持有成本，經濟口徑）", "US$m/MW-年", tk("IF_HoldEcon")[GEN[code]]["低成本"], tk("IF_HoldEcon", code), tk("IF_HoldEcon")[GEN[code]]["高成本"], "Derived",
        f"data/tokenomics_snapshot_{TKV}.json（{TK['source']['file']}，{TK['items']['IF_HoldEcon']['ref']}）", "Tokenomics WACC 10% 下的打平持有成本；＝US$B/GW-年")
for code, nm in (("H100", "h"), ("GB200", "b2"), ("GB300", "b3"), ("VR200", "vr")):
    inp(f"opx_{nm}", f"IF_OpexGW｜{code}（每 MW 年營運費用，不含折舊）", "US$m/MW-年", None, tk("IF_OpexGW", code), None, "Derived", f"data/tokenomics_snapshot_{TKV}.json")
for code, nm in (("GB300", "b3"), ("VR200", "vr")):
    inp(f"cit_{nm}", f"IF_CapexIT｜{code}（每 MW IT 資本支出）", "US$m/MW", None, tk("IF_CapexIT", code), None, "Derived", f"data/tokenomics_snapshot_{TKV}.json")
inp("cfac", "IF_CapexFacility（每 MW 機房資本支出）", "US$m/MW", None, tk("IF_CapexFacility", "VR200"), None, "Derived", f"data/tokenomics_snapshot_{TKV}.json")
for code, nm in (("H100", "h"), ("GB200", "b2"), ("GB300", "b3")):
    inp(f"dpi_{nm}", f"IF_DeprIT｜{code}（每 MW IT 年折舊）", "US$m/MW-年", None, tk("IF_DeprIT", code), None, "Derived", f"data/tokenomics_snapshot_{TKV}.json", "期初機隊汰換時遞減基礎折舊")
inp("life_it", "AI IT 折舊年限", "年", 5, 6, 7, "Derived", "Tokenomics IF_DeprLifeIT 6 年")
inp("life_fac", "機房折舊年限", "年", 15, 20, 25, "Derived", "Tokenomics IF_CapexFacility 12.67 ÷ IF_DeprFac 0.634＝20 年")
inp("phi_0", "資本支出當期折舊比例（在役時點與半年慣例）", "x", 0.0, 0.25, 0.5, "Assumed", "同 Alphabet")
inp("cip_0", "在建工程（2026-09-30）", "US$B", None, fb("ppe.cip.20260930"), None, "Verified", fs("ppe.cip.20260930"), "主要為伺服器與資料中心")
inp("cip_si", "在建工程中屬 SI 的比例", "%", 0.0, 0.85, 1.0, "Assumed", "判斷：9M26 SI 占資本支出 83%（39.995 ÷ 48.069）", "SI 部分 Q4 26 起依 IT／機房年限折舊（不另增 GW；同 Alphabet 修正三口徑，判斷題）", judg=True)
inp("cip_it", "在建工程（SI）中 IT 占比", "%", None, 0.8, None, "Assumed", "判斷：9M26 伺服器與網通 +20.5、資料中心基礎設施 +3.4（PP&E 附註）")
inp("da_si0", "SI 評價日在役資產年折舊（2026Q3 × 4）", "US$B/年", None, round(fb("seg.si.da.2026q3") * 4, 3), None, "Derived", fs("seg.si.da.2026q3"), "期初機隊汰換時遞減（同 Alphabet 修正一）")
inp("it_sh_da", "SI 基礎折舊中 IT 占比（汰換遞減上限）", "%", None, 0.8, None, "Assumed", "判斷：伺服器 43.2 對資料中心 6.3（PP&E 附註）")

sec("E. 命題模組：SI 每 GW 年營收（審查第 4 條；情境軸）")
inp("k30_A", "情境 A：FY2030 每 GW 年營收 ÷ Tokenomics 持有成本（k）", "x", 1.6, 2.3, 3.05, "Assumed",
    "判斷：公司已簽長約訂價的外部上緣——Tokenomics AL_SpendBasis 2026 新約倍數 1.36–2.30 的上緣；前版 1.6 的理由是「維持 2026Q3 校準值附近」，起點改用已簽合約後不再成立", "FY2026Q4＝校準 k0，線性到 FY2030，之後持平", judg=True)
inp("k30_B", "情境 B：FY2030 每 GW 年營收 ÷ Tokenomics 持有成本（k）", "x", 1.0, 1.25, 2.3, "Analogy",
    "借用 Alphabet：MAG 長約與現貨證據混合 k 約 1.2（Alphabet Thesis k_blend），不是 SpaceX 自己的續約資料（公司未揭露任何續約價）；合約到期後重新議價向持有成本收斂。高＝Tokenomics 2026 新約倍數上緣 2.30（續約能維持長約上緣）", "", judg=True)
inp("k30_C", "情境 C：FY2030 每 GW 年營收 ÷ Tokenomics 持有成本（k）", "x", None, 1.0, None, "Assumed",
    "判斷：算力供給追上後租金收斂到打平持有成本（報酬＝Tokenomics WACC 10%）", "", judg=True)
inp("conv_k", "k 收斂年數（Q4 26 起始值 → 情境值）", "年", 2, 4, 6, "Assumed", "同成長率收斂（FY2030 到位）",
    "Sens：2／6 年；另列「k 不收斂」一案（conv_k 極大，k 維持 k0）。注意：k0 隨 Tokenomics 持有成本重新校準、FY2030 k 為固定值，故持有成本同時推動營收")
inp("k0_ovr", "G2 校準 k0（0＝不用；Sens 高＝使情境 B 的 2027Q1 合併營收＝指引中值 35 的 k0，三情境同一 k0）", "x", None, 0,
    round(G2CAL["k0"], 4) if G2CAL else None, "Derived",
    "chat 端 10-30 二修：G2 只作 Sens，不改基準；k0 由 spacex/g2cal_v02.py 以整本重算解出（data/g2cal_v021_20261030.json；v0.2.1 重解）",
    "FY2030 k 仍為情境值；另列「G2 校準＋k 不收斂」一案（k0 維持到 FY2030）", judg=True)
inp("k0_cal", "k0 校準方式（4＝已簽合約月費，基準；3＝2026Q3 實績；2＝2026Q2 實績）", "—", 3, 4, None, "Assumed",
    "v0.3：改用公司已簽合約的月費（ct_*），因新約在 2026Q4 才上線，2026Q3 實績看不到；3＝前版口徑。G4 背景：CFO 稱 Q3 有一次性利益與客戶組合、Q4 毛利率回到 Q2 水準（2026Q3 法說逐字稿第 8 頁：「" + F["guide.gm.q4"]["quote"] + "」）",
    "2＝以 2026Q2 10-Q 的 SI S&I 2.194 × 4 ÷ Q2 平均在役 GW（1.0、1.4）校準（雲端服務自 Q2 才開始，Q2 只部分認列）", judg=True)

sec("F. SI 其他收入（Grok／Cursor／X 訂閱、資料授權、API；X 廣告）")
inp("cur_pf", "Cursor 備考補足（2026Q3 備考營收 − 實際營收）", "US$B/季", None, round((fv("cursor.proforma.rev.2026q3") - fv("is.rev.2026q3")) / 1000, 3), None, "Interested-party",
    fs("cursor.proforma.rev.2026q3"), "審查第 8 條：Cursor 2026-08-14 併入，Q3 只含約 1.5 月（608）；預測期以備考全季為起點（未經查核）")
inp("g27_nr", "SI 其他收入 FY2027 年增（以 Q4 26 備考年化為基期）", "%", 0.25, 0.5, 0.8, "Assumed",
    "判斷：Grok 訂閱與 API、Cursor（AI 程式助理）高速成長；公司未揭露拆分（A 段第 5 節）", "", judg=True)
inp("gl_nr", "SI 其他收入長期成長（FY2030 到位）", "%", 0.08, 0.15, 0.25, "Assumed", "判斷", "", judg=True)
inp("gl_ads", "X 廣告長期成長", "%", -0.03, 0.03, 0.08, "Assumed", "判斷：9M26 年減 5.7%、2026Q3 年增 18.5%（Q 頁）")
inp("conv_n", "成長率收斂年數（起始 → 長期值）", "年", None, 4, None, "Assumed", "同 Alphabet（FY2030 到達）")
inp("m_so_adj", "SI 其他 EBITDA 率調整（加在 2026Q3 校準值上）", "%", -0.1, 0.0, 0.1, "Assumed", "Thesis 頁 m_so0：2026Q3 SI 調整後 EBITDA 扣對外出租 EBITDA 後的殘差率", "Sens 用")
inp("sbc_cur_left", "Cursor 收購後服務期股權報酬：尚未認列（2026-09-30）", "US$B", None, round((fv("cursor.postSvcAwards") - fv("seg.si.sbcAcq.2026q3")) / 1000, 3), None, "Derived",
    "10-Q 附註：收購後服務期獎酬 23.376，約 2.8 年認列；2026Q3 已認列收購相關 SBC 1.217（事實總帳 cursor.postSvcAwards、seg.si.sbcAcq.2026q3）", "直線攤到 2029-06（Q4 26 起每年約 8.4）；非現金、DCF 不加回")
inp("sbc_cur_yrs", "Cursor 獎酬剩餘認列年數（2026-10-01 起）", "年", None, 2.65, None, "Derived", "2026-08-14 起 2.8 年 − 已過 0.13 年")

sec("G. Space（發射次數 × 每次收入＋發射與開發）")
inp("nl_q4", "Q4 26 客戶發射次數", "次", None, 12, None, "Assumed", "2026Q3 實際 12、Q2 10、Q1 7（Q 頁）")
inp("nl_27", "FY2027 客戶發射次數", "次", 40, 48, 60, "Assumed", "判斷：Q3 年化 48；2025 年 9M 36 次", judg=True)
inp("g_nl", "客戶發射次數年增（FY2028 起）", "%", 0.0, 0.05, 0.1, "Assumed", "判斷")
inp("g_rpl", "每次客戶發射收入年增", "%", 0.0, 0.03, 0.06, "Assumed", "判斷：起點＝9M26 發射服務 2.108 ÷ 29 次（Q 頁）")
inp("gl_ld", "發射與開發（政府開發合約等）長期成長", "%", 0.0, 0.08, 0.15, "Assumed", "判斷：起點＝9M 年增（Q 頁）；HLS 等里程碑收入不規則")
inp("m_spl", "Space 分部調整後 EBITDA 率 FY2030 到達", "%", 0.05, 0.2, 0.3, "Assumed", "判斷：9M26 −5.9%（Starship 開發）；FY2025 16.0%（424B4 原文 653 ÷ 4,086）", judg=True)
inp("cx_spl", "Space 資本支出占營收 FY2030 到達", "%", 0.2, 0.3, 0.5, "Assumed", "判斷：9M26 114%（Starship 量產與發射台）", judg=True)
inp("life_sp", "Space 新增資本支出折舊年限", "年", None, 10, None, "Assumed", "判斷：發射台、工廠與可重複使用載具")
inp("rem_sp", "Space 評價日在役資產剩餘折舊年數（基礎折舊直線遞減到 0）", "年", None, 5, None, "Assumed", "判斷")

sec("H. Connectivity（消費訂戶 × ARPU＋企業與政府）")
inp("nadd_q4", "Q4 26 消費訂戶淨增", "百萬", None, round(fv("seg.conn.kpi.subs.2026q3") - fv("seg.conn.kpi.subs.2026q2"), 2), None, "Interested-party",
    "2026Q3 淨增 13.6 − 12.0＝1.6（新聞稿 KPI）")
inp("nadd_A", "情境 A：FY2027 消費訂戶淨增", "百萬", None, 7.0, None, "Assumed", "判斷：Q3 年化 6.4；直連手機（EchoStar 頻譜）與新興市場", judg=True)
inp("nadd_B", "情境 B：FY2027 消費訂戶淨增", "百萬", 4.0, 5.5, 7.0, "Assumed", "判斷：Q3 年化 6.4，淨增逐步放緩", judg=True)
inp("nadd_C", "情境 C：FY2027 消費訂戶淨增", "百萬", None, 4.0, None, "Assumed", "判斷：低價方案帶來的增長放緩、競爭（Kuiper）", judg=True)
inp("nadd_dec", "FY2028 起淨增每年遞減", "%", None, 0.1, None, "Assumed", "判斷")
inp("arpu0", "消費 ARPU（2026Q3）", "US$/月", None, fv("seg.conn.kpi.arpu.2026q3"), None, "Interested-party", fs("seg.conn.kpi.arpu.2026q3"), "2025Q2 85 → 2026Q1 66 → Q3 69")
inp("g_arpu", "ARPU 年變動", "%", -0.05, -0.02, 0.0, "Assumed", "判斷：新興市場與低價方案占比上升（2025 年 ARPU 由 85 降到 66）")
inp("g0_eg_adj", "企業與政府：起始年增調整（加在 9M 年增上）", "%", None, 0.0, None, "Assumed", "起點＝9M26 年增（Q 頁）")
inp("gl_eg", "企業與政府長期成長", "%", 0.05, 0.1, 0.15, "Assumed", "判斷：航空、海事、Starshield 政府合約")
inp("m_cn", "Connectivity 分部調整後 EBITDA 率（預測期）", "%", 0.58, "=Q!B{mcn}", 0.7, "Derived", "9M26 Connectivity 調整後 EBITDA 8.183 ÷ 營收 12.796（Q 頁）")
inp("cx_cn", "Connectivity 資本支出占營收", "%", 0.25, "=Q!B{cxcn}", 0.4, "Derived", "9M26 4.242 ÷ 12.796（Q 頁）")
inp("life_cn", "Connectivity 新增資本支出折舊年限（衛星）", "年", None, 6, None, "Assumed", "判斷：Starlink V2 mini 設計壽命約 5 年")
inp("rem_cn", "Connectivity 評價日在役資產剩餘折舊年數", "年", None, 3, None, "Assumed", "判斷")
inp("spec_2h", "EchoStar 頻譜信用協議付款 Q4 26", "US$B", None, round((fv("spectrum.echostar.pay2026") - fv("spectrum.echostar.paid")) / 1000, 3), None, "Verified",
    "10-Q MD&A Spectrum Transaction：2026 年 1.241、已付 0.856（事實總帳 spectrum.echostar.pay2026、.paid）", "投資活動；頻譜按成本計（價值中性）")
inp("spec_27", "EchoStar 頻譜：FY2027 現金（清償指定債務最多 8.5＋信用協議 0.828）", "US$B", None, round(fv("spectrum.echostar.cash") + fv("spectrum.echostar.pay2027") / 1000, 3), None, "Verified",
    "10-Q MD&A：清償 EchoStar 指定債務最多 8.5（不足以現金補）、2027 年付款 0.828；預計 2027-11-30 交割", "股權部分（約 261.8M 股）列 Sens（dil_echo）；800 MHz 交易金額未揭露（未找到）")

sec("I. 損益與現金流")
inp("tax", "有效稅率（明確期 Q4 26–FY2032）", "%", 0.05, 0.12, 0.21, "Assumed", "判斷：累積虧損與淨營業虧損抵減；2026Q3 認列稅務利益（含評價備抵迴轉 0.449）", "", judg=True)
inp("tax_tv", "終值期稅率（FY2033 起）", "%", 0.12, 0.21, None, "Assumed", "10-30 chat 端定：淨營業虧損用完後回到美國聯邦法定 21%", "Sens 低＝12% 永續（舊口徑）", judg=True)
inp("r_cash", "現金收益率", "%", None, round(fb("is.intInc.2026q3") * 4 / ((fb("bs.cash.20260630") + fb("bs.mktSec.20260630") + fb("bs.cash.20260930") + fb("bs.mktSec.20260930")) / 2), 4), None, "Derived",
    "2026Q3 利息收入 0.873 × 4 ÷ 平均現金與有價證券（6-30 100.0、9-30 89.9）")
inp("r_debt", "債務利率（含失敗售後租回；新債沿用）", "%", None, round(-fb("is.intExp.2026q3") * 4 / fb("debt.totalDebt.principal.20260930"), 4), 0.0828, "Derived",
    "2026Q3 利息費用 0.675 × 4 ÷ 債務本金 38.0；高值 8.28%＝Apollo GPU 設備主融資租賃加權利率（8-K 2026-12-04，Item 2.03）",
    "Apollo GPU 融資租賃：8-K 2026-10-26（10-24 簽約束性承諾書，本金合計約 40、租期 5–5.25 年、2027H1 起租）→ 8-K 2026-12-04（12-01 正式簽約：設備購價上限約 51.3、其中融資本金約 43.6、期初租金 15% 約 7.7、加權利率約 8.28%、租期約 5 年）。"
    "本模型 SI 資本支出由 CF 頁現金與新債支應，未單獨建這筆租賃；基準新債利率維持實績 7.10%，Sens 高值改 8.28%（v0.2.13，Gemini G-A01 第 20 批 A01-spacex-02）")
inp("dil", "股數年稀釋（股權報酬）", "%", 0.0, 0.01, 0.02, "Assumed", "同 Alphabet 模板每年 1%")
inp("wc_k", "營運資金變動 ÷ 營收增量（流入）", "%", 0.0, round(sum(fv(f"cf.wc.{k}.9m2026") for k in ("ar", "inv", "prepaid", "ap", "dr", "oth")) / (fv("seg.total.rev.9m2026") - fv("seg.total.rev.9m2025")), 4), 0.1, "Derived",
    "9M26 營運資金六列合計 0.375 ÷ 營收增量 13.369（遞延收入 +4.9 被應收、存貨抵銷）")
inp("min_cash", "最低現金", "US$B", None, 30, None, "Assumed", "判斷：約一季資本支出")
inp("lev_max", "融資可行性檢查：淨負債 ÷ 合併調整後 EBITDA 上限", "x", 4.0, 4.5, 5.0, "Assumed", "Andy 2026-11-09 同意（驗收 B4、J3）；與 Oracle 模型槓桿檢查 4.5 一致",
    "只影響 CF 頁檢查列的 WARN，不進目標價（Sens 豁免）", judg=True)
inp("icr_min", "融資可行性檢查：利息保障倍數（合併調整後 EBITDA ÷ 利息費用）下限", "x", 2.5, 3.0, 4.0, "Assumed", "Andy 2026-11-09 同意（驗收 B4、J3）",
    "只影響 CF 頁檢查列的 WARN，不進目標價（Sens 豁免）", judg=True)
for p, v in (("2H", fb("debt.maturity.2026Q4")), (27, fb("debt.maturity.2027")), (28, fb("debt.maturity.2028")), (29, fb("debt.maturity.2029")), (30, fb("debt.maturity.2030")), (31, 5.0), (32, 5.0)):
    inp(f"mat_{p}", f"債務到期（推定主要為 Valor 失敗售後租回本金）{YH[p]}", "US$B", None, v, None, "Verified" if p not in (31, 32) else "Assumed",
        "10-Q 附註 9 到期表；SpaceX Notes 2031-07-15 前無重大本金（MD&A）→ 2026Q4–2030 推定主要為失敗售後租回與設備融資攤還" if p == "2H" else ("判斷：FY2031 起 5.0／年（其後 25.2 未分年）" if p in (31, 32) else "10-Q 附註 9 到期表（同 Q4 26E 列）"))
for p, v in (("2H", fb("debt.finLease.principal.20260930") / 8), (27, 0.25), (28, 0.2), (29, 0.15), (30, 0.1), (31, 0.1), (32, 0.1)):
    inp(f"lease_{p}", f"融資租賃本金 {YH[p]}", "US$B", None, round(v, 3), None, "Assumed", "判斷：融資租賃負債 0.983；9M26 本金 0.270" if p == "2H" else "判斷：10-Q 融資租賃負債 0.983（2026-09-30）分年攤還、逐年遞減；公司未揭露分年本金，六年合計 0.90 不超過負債餘額")

sec("I2. 2026 年 9M 實績（CF 頁；10-Q 現金流量表）")
inp("cfo_9m", "9M26 營運現金流", "US$B", None, fb("cf.cfo.9m2026"), None, "Verified", fs("cf.cfo.9m2026"))
inp("capex_9m", "9M26 購置不動產與設備（＝分部資本支出合計）", "US$B", None, -fb("cf.capex.9m2026"), None, "Verified", fs("cf.capex.9m2026"))
inp("ppefin_9m", "9M26 以其他融資取得 PP&E（非現金，未入資本支出）", "US$B", None, fb("cf.ppeFin.9m2026"), None, "Verified", fs("cf.ppeFin.9m2026"))
inp("lease_1H", "9M26 融資租賃本金", "US$B", None, -fb("cf.flPrin.9m2026"), None, "Verified", fs("cf.flPrin.9m2026"))
inp("slb_1H", "9M26 失敗售後租回本金償還", "US$B", None, 0.0, None, "Derived", "未單獨揭露（含在償還債務 39.845；主要為過橋貸款與 xAI 舊債清償）→ 0", "資料缺口")
inp("debt_1H", "9M26 債務淨流入（發行 − 償還 − 發行成本 − 清償溢價）", "US$B", None,
    round(fb("cf.debtIss.9m2026") + fb("cf.debtRep.9m2026") + fb("cf.debtCost.9m2026") + fb("cf.extPrem.9m2026"), 3), None, "Derived",
    "10-Q 現金流量表：發行 51.834 − 償還 39.845 − 成本 − 清償溢價 1.153")
inp("eq_1H", "9M26 股權淨流入（IPO 淨額＋IPO 前發行＋員工認股 − 買回 − 代扣稅）", "US$B", None,
    round(fb("cf.ipo.9m2026") + fb("cf.stockIss.9m2026") + fb("cf.espp.9m2026") + fb("cf.buyback.9m2026") + fb("cf.taxNet.9m2026"), 3), None, "Derived",
    "10-Q 現金流量表：IPO 淨額 85.675、IPO 前發行 8.319、買回 −4.426 等")
inp("sh_dil_1H", "9M26 稀釋加權股數（EPS 用）", "十億股", None, fv("is.shDil.9m2026") / 1000, None, "Verified", fs("is.shDil.9m2026"))
inp("deemed_1H", "9M26 視同股利（特別股轉換；歸屬普通股淨利扣除）", "US$B", None, fb("is.deemedDiv.9m2026"), None, "Verified", fs("is.deemedDiv.9m2026"))

sec("J0. 對照（Recon）")
GT = lambda i: f"{F[i]['source']}：「{F[i]['quote']}」（事實總帳 {i}）"
inp("gw_ye26_co", "公司 Q2 法說：2026 年底名目算力逾 2 GW", "GW", None, fv("guide.gw.ye2026.q2call"), None, "Interested-party", GT("guide.gw.ye2026.q2call"), "只作對照，不進模型（v0.1 二手轉述 → 原文）")
inp("g_gw_oct", "公司 Q3 法說：2026-10 底名目算力近 2 GW", "GW", None, fv("guide.gw.oct2026"), None, "Interested-party", GT("guide.gw.oct2026"), "只作對照，不進模型")
inp("g_gw27x", "公司 Q3 法說：2027 年 SI 算力 20 GW 以上（機率上升）", "GW", None, fv("guide.gw.ye2027.stretch"), None, "Interested-party", GT("guide.gw.ye2027.stretch"), "只作對照，不進模型（G3）")
inp("g_arr", "公司指引：2026 年 12 月 ARR（＝12 月單月營收 × 12）", "US$B", None, fv("guide.arr.dec2026"), None, "Interested-party", GT("guide.arr.dec2026"), "只作對照，不進模型（G2）")
inp("g_rq1", "公司指引：2027Q1 合併營收（區間中值；低／高＝指引區間）", "US$B", fv("guide.rev.2027q1.lo"), (fv("guide.rev.2027q1.lo") + fv("guide.rev.2027q1.hi")) / 2, fv("guide.rev.2027q1.hi"),
    "Interested-party", GT("guide.rev.2027q1.lo"), "只作對照，不進模型（G2：只作校準檢查，不硬套）")
inp("g_backlog", "公司法說：Backlog（2026-09-30）", "US$B", None, fv("guide.backlog.total"), None, "Interested-party", GT("guide.backlog.total"), "只作對照，不進模型（G7；10-Q 62.959）")
inp("g_backlog_dr", "公司法說：Backlog 中已列遞延收入", "US$B", None, fv("guide.backlog.deferred"), None, "Interested-party", GT("guide.backlog.deferred"), "只作對照，不進模型（G7）")
inp("g_backlog_1y", "公司法說：Backlog 一年內認列", "US$B", None, fv("guide.backlog.1y"), None, "Interested-party", GT("guide.backlog.1y"), "只作對照，不進模型（G7）")
inp("g_cur_eq", "公司法說：Cursor 收購股權價值", "US$B", None, fv("guide.cursor.equity"), None, "Interested-party", GT("guide.cursor.equity"), "只作對照，不進模型（G6）")
inp("g_cur_ret", "公司法說：Cursor 留任與替換獎酬（約三年認列）", "US$B", None, fv("guide.cursor.retention"), None, "Interested-party", GT("guide.cursor.retention"), "只作對照，不進模型（G6：以 10-Q 22.159、2.65 年為準）")
inp("g_ppw", "公司法說：算力定價略高於每瓦 30–50 美元區間上緣", "US$/W", None, fv("guide.price.perWatt.hi"), None, "Interested-party", GT("guide.price.perWatt.hi"), "只作對照，不進模型（口徑未說明）")
inp("backlog", "Backlog（2026-09-30，未分分部）", "US$B", None, fb("backlog.total.20260930"), None, "Verified", fs("backlog.total.20260930"), "67% 一年內、27% 一至三年")
inp("cloud_q2", "2026Q2 新簽雲端服務合約（合約金額）", "US$B", None, fb("si.cloud.contracted.2026q2"), None, "Interested-party", fs("si.cloud.contracted.2026q2"))
inp("commit_27", "不可取消承諾 FY2027（SI 基礎設施、第三方雲容量、頻譜等）", "US$B", None, fb("commit.uncond.2027"), None, "Verified", fs("commit.uncond.2027"), "未拆分算力採購與頻譜")
SWS = CONS["annual"]["stale"]
for y in ("2026", "2027", "2028"):
    for k_, lab in (("revenue", "營收"), ("earnings", "淨利"), ("fcf", "自由現金流")):
        inp(f"c_{k_}_{y[2:]}", f"過期共識 {lab} FY{y}（Simply Wall St，2026-06-22）", "US$B", None, SWS[f"FY{y}"][k_] / 1000, None, "Interested-party",
            SWS["source"] + "（網址見 data/consensus_spcx_20261030.json）" if (y == "2026" and k_ == "revenue") else "同上", "Q3 後年度共識未找到（A 段已搜尋 MarketBeat、StockAnalysis、S&P MI、Chartmill）；只作方向對照" if (y == "2026" and k_ == "revenue") else "")

sec("H. 已簽算力合約月費（v0.3；起始倍數 k0 的來源）")
inp("ct_ant", "Anthropic 合約：滿載月費（預計 2026-12 達成）", "US$B/月", None, 3.1, None, "Interested-party",
    "Anthropic S-1 揭露，經 https://teslanorth.com/2026/11/09/cheaper-ai-compute-spacex-revenue/ 與 https://capefearadvisors.substack.com/p/anthropic-and-spacex-one-relationship 轉述（S-1 原文本次未直接讀取）",
    "上限 120.5 至 2029 年；不可取消期分別到 2027-01、2027-03，之後任一方 90 天通知可終止")
inp("ct_goog", "Google 合約：月費（2026-10 至 2029-06，約 11 萬顆 GPU）", "US$B/月", None, 0.92, None, "Interested-party",
    "https://techcrunch.com/2026/06/05/google-will-pay-spacex-920m-per-month-for-compute/", "2026-12-31 後任一方 90 天通知可終止")
inp("ct_4th", "第四份代管合約：月費（2026-12-01 起；對手方未具名）", "US$B/月", 0.0, 1.11, None, "Interested-party",
    "https://sectorplaybook.substack.com/p/spacexs-fastest-growing-business（單一二手來源）", "可能與 Anthropic 增補合約重複；低＝0（視為重複）", judg=True)

# v0.2.6（驗收 M8，A2）：每列單一主要標記。來源字串以「事實總帳 …；標記）」結尾時，若事實總帳標記較弱（Derived／Interested-party），主要標記不得寫 Verified
TAG_RANK = {"Verified": 0, "Interested-party": 1, "Derived": 2}
def norm_tag(tag, src, item=""):
    m = re.search(r"事實總帳 [^；]*；([A-Za-z-]+)）$", str(src or ""))
    if m and tag == "Verified" and m.group(1) in ("Derived", "Interested-party"): return m.group(1)
    # 獨立核對 11-09：由兩個以上原文數字相加減者（來源或項目寫「＋」「 − 」，或引用兩個以上事實總帳鍵）一律 Derived
    t = f"{src or ''}｜{item or ''}"
    if tag == "Verified" and (re.search(r"\d\s*＋|＋\s*\d|\d \− \d", t) or re.search(r"事實總帳 [^）]*、", str(src or ""))): return "Derived"
    return tag
def incentive(src):
    t = str(src or "")
    if any(k in t for k in ("MarketBeat", "Simply Wall St", "分析師", "共識", "賣方")): return "賣方分析師：評等與交易業務誘因，目標價傾向跟隨股價"
    if "法說" in t or "逐字稿" in t: return "公司管理層（法說口頭陳述）：募資與股價誘因，未經查核、可能偏樂觀"
    return "公司自揭（新聞稿／KPI，非財報附註）：呈現成長的誘因，口徑由公司定義"

# 寫入 In
# 2026-12-14：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
ROWS = _tdb.own(ROWS, __file__, has_src2=False, variant=bool(STAGE != 99))
IN_ROW = {}
r = 4
for row in ROWS:
    if row[0] == "sec":
        IN.cell(r, 1, row[1]).font = BOLD; r += 1; continue
    key = row[0]
    IN_ROW[key] = r; r += 1
r = 4
for row in ROWS:
    if row[0] == "sec":
        r += 1; continue
    key, item, unit, lo, base, hi, tag, src, note, judg = row
    if key in OVR: base = OVR[key]
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for j, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            c = IN.cell(r, j, v)
            if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
            c.number_format = "0.0%" if unit == "%" else ("0.0000" if unit == "x" else "#,##0.000")
    tag = norm_tag(tag, src, item)
    IN.cell(r, 7, tag); IN.cell(r, 8, src); IN.cell(r, 9, note)
    if tag == "Interested-party":
        inc = incentive(src)
        if "只作對照，不進模型" in str(note): inc += "；只作對照，不進模型"
        IN.cell(r, 10, inc)
    if judg:
        for cc in range(1, 10): IN.cell(r, cc).fill = KEY
    dn(key, f"In!$E${r}")
    r += 1
IN_LAST = r - 1   # v0.2.6：輸入指紋範圍 In!D4:F{IN_LAST}（情境驅動對照以上）
SCN_ROWS = [("scn_k", "SI 每 GW 年營收 ÷ Tokenomics 持有成本（k）FY2030 到達", "x", ("k30_A", "k30_B", "k30_C"), "0.00", "Q4 26 起由已簽合約起始值 k0 線性收斂"),
            ("scn_n", "Starlink 消費訂戶 FY2027 淨增", "百萬", ("nadd_A", "nadd_B", "nadd_C"), "0.0", "FY2028 起每年遞減 nadd_dec"),
            ("scn_w", "情境權重", "%", ("tp_wA", "tp_wB", "tp_wC"), "0%", "[判斷] 黃底，Andy 可改")]
r += 1
IN.cell(r, 1, "J. 情境驅動對照（三情境並排，進主模型的加權目標價；本節只引用上方各列，修改請改上方藍字。上方「敏感度低／高」欄只用於 Sens 頁，不進目標價）").font = BOLD; r += 1
hdr(IN, r, ["鍵", "項目", "單位", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "標記", "說明"]); r += 1
for key, item, unit, ks, fmt, note in SCN_ROWS:
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for j, k_ in zip((4, 5, 6), ks):
        IN.cell(r, j, f"=E{IN_ROW[k_]}" if k_ else 0).number_format = fmt
    IN.cell(r, 7, "Derived"); IN.cell(r, 8, "引用 In 頁 " + "／".join(k_ for k_ in ks if k_) + "；" + note)
    r += 1
for col, w in zip("ABCDEFGHIJ", [14, 64, 12, 10, 11, 10, 16, 90, 80, 50]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"

# =====================================================================================================
# Q：實績（2025Q2–2026Q3、9M25、9M26、FY2025、2025Q4）
Q["A1"] = ("Q — 實績（US$B；EPS 美元；股數十億股；GW、訂戶、次數為原單位）。資料取自 data/spacex_facts_2026q3.json（10-Q 2026Q3、Q3 新聞稿、Q2 新聞稿兩讀核對）與 data/spacex_facts_v02.json；"
           "FY2025＝424B4 原文（v0.2 取代 v0.1 二手值；比較期已依共同控制追溯重編，424B4 第 17 頁）；2025Q4＝FY2025 − 9M25（衍生）。FY2025 的 Connectivity、SI 子列 424B4 未揭露（Space 子列以占比衍生）")
Q["A2"] = "核對列（實績必須為 0）：子列合計＝分部、分部合計＝合併（營收、營業利益、分部調整後 EBITDA、資本支出）、分部調整後 EBITDA 恆等式、損益表恆等式"
QCOLS = ["2025q2", "2025q3", "2026q1", "2026q2", "2026q3", "9m2025", "9m2026", "fy2025", "2025q4"]
QH = ["2025Q2", "2025Q3", "2026Q1", "2026Q2", "2026Q3", "9M25", "9M26", "FY2025", "2025Q4（衍生）"]
QC = dict(zip(QCOLS, "BCDEFGHIJ"))
hdr(Q, 3, ["項目"] + QH + ["標記", "來源", "來源誘因（Interested-party 列；混合來源列寫其他欄位）"])
QR = {}
SRCQ = "10-Q 2026Q3 附註 3、18（四期）；Q3 新聞稿（2026Q2 欄，2026Q2 10-Q 附註 18 互核一致）；Q2 新聞稿（2026Q1、2025Q2）；FY2025＝424B4 原文第 116、131–135 頁（事實總帳 seg.*／is.*）；2025Q4＝FY2025 − 9M25"
PER5 = ["2025q3", "2026q2", "2026q3", "9m2025", "9m2026"]


def qrow(r, key, label, fid=None, scale=1000, neg=False, formula=None, fmt="#,##0.000", tag=None, src=SRCQ, cols=None):
    # v0.2.6（驗收 M8，A2）：標記改為單一主要標記——公式列＝Derived；原文列取所用事實總帳標記中最弱者（Interested-party 弱於 Verified）
    Q.cell(r, 1, label); QR[key] = r
    _tags = set()
    for c in (cols or QCOLS):
        col = QC[c]
        if formula:
            Q[f"{col}{r}"] = "=" + formula(col)
        elif c == "2025q4":
            if isinstance(Q[f"I{r}"].value, (int, float)) and isinstance(Q[f"G{r}"].value, (int, float)):
                Q[f"J{r}"] = f"=I{r}-G{r}"
            else:
                continue
        else:
            iid = f"{fid}.{c}"
            if iid not in F or F[iid]["value"] is None: continue
            v = F[iid]["value"]; _tags.add((c, F[iid]["tag"].strip("[]")))
            Q[f"{col}{r}"] = (-v if neg else v) / scale
            Q[f"{col}{r}"].font = BLUE
        Q[f"{col}{r}"].number_format = fmt
    _ip = [QH[QCOLS.index(c)] for c, t in sorted(_tags, key=lambda x: QCOLS.index(x[0])) if t == "Interested-party"]
    if tag is None:
        _main = {c: t for c, t in _tags}.get("2026q3") or {c: t for c, t in _tags}.get("9m2026")
        if formula: tag = "Derived"
        elif _main: tag = "Derived" if _main not in ("Verified", "Interested-party") else _main   # 主要標記＝最近一期（2026Q3）原文的標記
        elif _ip: tag = "Interested-party"
        else: tag = "Verified" if all(t == "Verified" for _, t in _tags) and _tags else "Derived"
    Q.cell(r, 11, tag); Q.cell(r, 12, src)
    if _ip:
        Q.cell(r, 13, ("" if tag == "Interested-party" else "Interested-party 欄：" + "、".join(_ip) + "（新聞稿）。")
               + "公司自揭（新聞稿／KPI）：呈現成長的誘因，口徑由公司定義")


r = 4
SEGS = (("space", "Space"), ("conn", "Connectivity"), ("si", "SI（原 AI）"))
Q.cell(r, 1, "營收（官方分部與子列）").font = BOLD; r += 1
NOFY = [c for c in QCOLS if c not in ("fy2025", "2025q4")]
qrow(r, "launchSvc", "Launch Services", "seg.space.launchSvc"); r += 1
qrow(r, "launchDev", "Launch & Development", "seg.space.launchDev"); r += 1
qrow(r, "space", "Space（分部）", "seg.space.rev"); r += 1
qrow(r, "chk_sp", "檢查：Space 子列合計 − Space", formula=lambda c: f"{c}{QR['launchSvc']}+{c}{QR['launchDev']}-{c}{QR['space']}", fmt="0.000", tag="—", src="—"); r += 1
qrow(r, "consumer", "Consumer", "seg.conn.consumer"); r += 1
qrow(r, "entGov", "Enterprise & Government", "seg.conn.entGov"); r += 1
qrow(r, "conn", "Connectivity（分部）", "seg.conn.rev"); r += 1
qrow(r, "chk_cn", "檢查：Connectivity 子列合計 − Connectivity", formula=lambda c: f"{c}{QR['consumer']}+{c}{QR['entGov']}-{c}{QR['conn']}", fmt="0.000", tag="—", src="—", cols=NOFY); r += 1
qrow(r, "ads", "Advertising", "seg.si.ads"); r += 1
qrow(r, "ssi", "SI Solutions & Infrastructure", "seg.si.siSI"); r += 1
qrow(r, "si", "SI（分部）", "seg.si.rev"); r += 1
qrow(r, "chk_si", "檢查：SI 子列合計 − SI", formula=lambda c: f"{c}{QR['ads']}+{c}{QR['ssi']}-{c}{QR['si']}", fmt="0.000", tag="—", src="—", cols=NOFY); r += 1
qrow(r, "rev", "合併營收", "seg.total.rev"); r += 1
qrow(r, "chk_rev", "檢查：分部合計 − 合併營收", formula=lambda c: f"{c}{QR['space']}+{c}{QR['conn']}+{c}{QR['si']}-{c}{QR['rev']}", fmt="0.000", tag="—", src="—"); r += 1
r += 1
for key, nm in (("ebit", "分部營業利益（損失）"), ("adjEbitda", "分部調整後 EBITDA（公司定義，不含 SBC）"), ("capex", "分部資本支出（購置不動產與設備）")):
    Q.cell(r, 1, nm).font = BOLD; r += 1
    for s, lab in SEGS:
        qrow(r, f"{key}_{s}", f"{lab}：{nm[:nm.index('（') if '（' in nm else len(nm)]}", f"seg.{s}.{key}"); r += 1
    qrow(r, f"{key}_tot", f"合計：{nm[:nm.index('（') if '（' in nm else len(nm)]}", f"seg.total.{key}"); r += 1
    cols = QCOLS                                       # v0.2：FY2025 Space 資本支出原文到位，四項皆對帳
    qrow(r, f"chk_{key}", f"檢查：分部合計 − 合併（{nm[:nm.index('（') if '（' in nm else len(nm)]}）",
         formula=lambda c, key=key: f"{c}{QR[key + '_space']}+{c}{QR[key + '_conn']}+{c}{QR[key + '_si']}-{c}{QR[key + '_tot']}", fmt="0.000", tag="—", src="—", cols=cols); r += 1
    r += 1
Q.cell(r, 1, "分部調整後 EBITDA 調節項（折舊攤銷、股權報酬、收購相關、重組、減損）").font = BOLD; r += 1
for s, lab in SEGS:
    qrow(r, f"da_{s}", f"{lab}：折舊攤銷", f"seg.{s}.da", cols=NOFY); r += 1
    qrow(r, f"sbc_{s}", f"{lab}：股權報酬（一般）", f"seg.{s}.sbc", cols=NOFY); r += 1
qrow(r, "sbcAcq_si", "SI：收購相關股權報酬（Cursor）", "seg.si.sbcAcq", cols=NOFY); r += 1
qrow(r, "acq_si", "SI：收購成本", "seg.si.acqCost", cols=NOFY); r += 1
qrow(r, "restr_si", "SI：重組費用（X）", "seg.si.restr", cols=NOFY); r += 1
qrow(r, "imp_sp", "Space：減損", "seg.space.impair", cols=NOFY); r += 1
for s, lab in SEGS:
    extra = {"space": f"+N({{c}}{QR['imp_sp']})", "conn": "", "si": f"+N({{c}}{QR['sbcAcq_si']})+N({{c}}{QR['acq_si']})+N({{c}}{QR['restr_si']})"}[s]
    qrow(r, f"chk_e_{s}", f"檢查：{lab} 調整後 EBITDA − (營業利益＋折舊攤銷＋SBC＋其他調節)",
         formula=lambda c, s=s, extra=extra: f"{c}{QR['adjEbitda_' + s]}-({c}{QR['ebit_' + s]}+{c}{QR['da_' + s]}+{c}{QR['sbc_' + s]}" + extra.replace("{c}", c) + ")",
         fmt="0.000", tag="—", src="五期（10-Q／Q3 新聞稿）", cols=PER5); r += 1
r += 1
Q.cell(r, 1, "營運指標").font = BOLD; r += 1
qrow(r, "nlc", "客戶發射（次）", "seg.space.kpi.launchCust", scale=1, fmt="0", cols=NOFY); r += 1
qrow(r, "nlt", "發射合計（次）", "seg.space.kpi.launchTot", scale=1, fmt="0", cols=NOFY); r += 1
qrow(r, "subs", "Starlink 消費訂戶（百萬，期末）", "seg.conn.kpi.subs", scale=1, fmt="0.0", cols=NOFY); r += 1
qrow(r, "arpu", "消費 ARPU（美元／月）", "seg.conn.kpi.arpu", scale=1, fmt="0", cols=NOFY); r += 1
qrow(r, "gw", "SI 名目算力（GW，期末；IT 口徑）", "seg.si.kpi.gw", scale=1, fmt="0.0", cols=NOFY + ["fy2025"]); r += 1
r += 1
Q.cell(r, 1, "合併損益（10-Q 四期；2026Q2 只有新聞稿 Highlights）").font = BOLD; r += 1
IS4 = ["2025q3", "2026q3", "9m2025", "9m2026"]
qrow(r, "costs", "成本費用合計", "is.costs", cols=IS4); r += 1
qrow(r, "is_ebit", "營業利益", "is.ebit", cols=IS4 + ["2026q2"]); r += 1
qrow(r, "chk_cost", "檢查：營收 − 成本費用 − 營業利益", formula=lambda c: f"{c}{QR['rev']}-{c}{QR['costs']}-{c}{QR['is_ebit']}", fmt="0.000", tag="—", src="—", cols=IS4); r += 1
qrow(r, "intExp", "利息費用（含 Valor 關係人）", "is.intExp", cols=IS4); r += 1
qrow(r, "intInc", "利息收入", "is.intInc", cols=IS4); r += 1
qrow(r, "oie", "其他收益（費用）淨額", "is.oie", cols=IS4); r += 1
qrow(r, "pt", "稅前利益", "is.pretax", cols=IS4); r += 1
qrow(r, "chk_pt", "檢查：營業利益＋利息＋其他 − 稅前", formula=lambda c: f"{c}{QR['is_ebit']}+{c}{QR['intExp']}+{c}{QR['intInc']}+{c}{QR['oie']}-{c}{QR['pt']}", fmt="0.000", tag="—", src="—", cols=IS4); r += 1
qrow(r, "taxa", "所得稅費用（負值＝利益）", "is.tax", cols=IS4); r += 1
qrow(r, "ni", "淨利（損）", "is.ni", cols=IS4 + ["2026q2"]); r += 1
qrow(r, "chk_ni", "檢查：稅前 − 所得稅 − 淨利", formula=lambda c: f"{c}{QR['pt']}-{c}{QR['taxa']}-{c}{QR['ni']}", fmt="0.000", tag="—", src="—", cols=IS4); r += 1
qrow(r, "nic", "歸屬普通股淨利（扣視同股利）", "is.niCommon", cols=IS4); r += 1
qrow(r, "eps", "EPS（稀釋，美元）", "is.epsDil", scale=1, fmt="0.00", cols=IS4 + ["2026q2"]); r += 1
qrow(r, "shd", "稀釋加權股數（十億股）", "is.shDil", fmt="0.000", cols=IS4 + ["2026q2"]); r += 1
r += 1
Q.cell(r, 1, "現金流（9M；10-Q 現金流量表）").font = BOLD; r += 1
CF2 = ["9m2025", "9m2026"]
qrow(r, "cfo", "營運現金流", "cf.cfo", cols=CF2); r += 1
qrow(r, "cfda", "折舊攤銷", "cf.da", cols=CF2); r += 1
qrow(r, "cfsbc", "股權報酬", "cf.sbc", cols=CF2); r += 1
qrow(r, "cx", "資本支出（購置不動產與設備）", "cf.capex", neg=True, cols=CF2); r += 1
qrow(r, "chk_cx", "檢查：資本支出 − 分部資本支出合計", formula=lambda c: f"{c}{QR['cx']}-{c}{QR['capex_tot']}", fmt="0.000", tag="—", src="—", cols=CF2); r += 1
qrow(r, "ppefin", "以其他融資取得 PP&E（非現金）", "cf.ppeFin", cols=CF2); r += 1
qrow(r, "flp", "融資租賃本金", "cf.flPrin", neg=True, cols=CF2); r += 1
qrow(r, "fcf_co", "公司口徑 FCF（營運現金 − 資本支出）", formula=lambda c: f"{c}{QR['cfo']}-{c}{QR['cx']}", tag="Derived", src="—", cols=CF2); r += 1
r += 1
Q.cell(r, 1, "核對彙總（實績必須為 0）").font = BOLD; r += 1
QCHK = [k for k in QR if k.startswith("chk_")]
Q.cell(r, 1, "檢查：上列核對列絕對值合計"); QR["chk_all"] = r
Q[f"B{r}"] = "=" + "+".join(f"SUMPRODUCT(ABS(B{QR[k]}:J{QR[k]}))" for k in QCHK); Q[f"B{r}"].number_format = "0.000"; r += 1
Q.cell(r, 1, "檢查：9M26 − (2026Q1＋Q2＋Q3)（三分部營收、營業利益、調整後 EBITDA、資本支出）"); QR["chk_9m"] = r
Q[f"B{r}"] = "=" + "+".join(f"ABS(H{QR[k]}-D{QR[k]}-E{QR[k]}-F{QR[k]})" for k in ("space", "conn", "si", "ebit_space", "ebit_conn", "ebit_si", "adjEbitda_space", "adjEbitda_conn", "adjEbitda_si", "capex_space", "capex_conn", "capex_si"))
Q[f"B{r}"].number_format = "0.000"; r += 2

Q.cell(r, 1, "推導量（Seg、PL、Thesis 頁的起始值；[Derived]）").font = BOLD; r += 1
hdr(Q, r, ["項目", "數值", "說明"]); r += 1
def qd(key, label, formula, fmt="0.0%", note=""):
    global r
    Q.cell(r, 1, label); Q[f"B{r}"] = formula; Q[f"B{r}"].number_format = fmt; Q.cell(r, 3, note)
    dn(key, f"Q!$B${r}"); QR[key] = r; r += 1
qd("g0_ld", "9M 年增：Launch & Development", f"=H{QR['launchDev']}/G{QR['launchDev']}-1", note="9M26 ÷ 9M25 − 1（G5：近四季年增需 2024Q4〔9M2024 未揭露〕，且 FY2025 Connectivity、SI 子列 424B4 未揭露 → 維持 9M 年增）")
qd("g0_eg", "9M 年增：Enterprise & Government", f"=H{QR['entGov']}/G{QR['entGov']}-1")
qd("g0_ads", "9M 年增：Advertising（X）", f"=H{QR['ads']}/G{QR['ads']}-1")
qd("rpl0", "每次客戶發射收入（9M26）", f"=H{QR['launchSvc']}/H{QR['nlc']}", "0.0000", "US$B／次")
qd("m_sp0", "Space 調整後 EBITDA 率（9M26）", f"=H{QR['adjEbitda_space']}/H{QR['space']}")
qd("m_cn0", "Connectivity 調整後 EBITDA 率（9M26）", f"=H{QR['adjEbitda_conn']}/H{QR['conn']}")
qd("cx_sp0", "Space 資本支出 ÷ 營收（9M26）", f"=H{QR['capex_space']}/H{QR['space']}")
qd("cx_cn0", "Connectivity 資本支出 ÷ 營收（9M26）", f"=H{QR['capex_conn']}/H{QR['conn']}")
for s, lab in SEGS:
    qd(f"sbcr_{s}", f"{lab} 一般股權報酬 ÷ 營收（2026Q3）", f"=F{QR['sbc_' + s]}/F{QR[s]}", note="2026Q3 單季（IPO 後首個完整季）")
qd("da_sp0", "Space 年折舊（2026Q3 × 4）", f"=F{QR['da_space']}*4", "#,##0.000")
qd("da_cn0", "Connectivity 年折舊（2026Q3 × 4）", f"=F{QR['da_conn']}*4", "#,##0.000")
qd("uplift", "消費營收 ÷ (平均訂戶 × ARPU × 3)（2026Q3；含 Kits 等）", f"=F{QR['consumer']}/((E{QR['subs']}+F{QR['subs']})/2*F{QR['arpu']}/1000*3)", "0.000",
   "Kits（產品）收入全屬 Connectivity、未拆消費／企業（A 段第 9 節）→ 以本係數併入消費")
qd("avg_gw_q3", "2026Q3 平均在役名目算力", f"=(E{QR['gw']}+F{QR['gw']})/2", "0.000", "GW")
qd("ssi_q3", "2026Q3 SI Solutions & Infrastructure", f"=F{QR['ssi']}", "#,##0.000")
qd("avg_gw_q2", "2026Q2 平均在役名目算力（G4 Sens 用）", f"=(D{QR['gw']}+E{QR['gw']})/2", "0.000", "GW；2026Q2 10-Q 名目算力 1.4（6-30）與 Q2 新聞稿 1.0（3-31）")
qd("ssi_q2", "2026Q2 SI Solutions & Infrastructure（G4 Sens 用）", f"=E{QR['ssi']}", "#,##0.000", "2026Q2 10-Q 附註 3：2.194（與新聞稿一致）")
qd("ssi_h2", "2026Q2＋Q3 SI Solutions & Infrastructure（雲端服務自 Q2 開始）", f"=E{QR['ssi']}+F{QR['ssi']}", "#,##0.000")
qd("si_q3", "2026Q3 SI 營收", f"=F{QR['si']}", "#,##0.000")
qd("sie_q3", "2026Q3 SI 調整後 EBITDA", f"=F{QR['adjEbitda_si']}", "#,##0.000")
qd("ads_q3", "2026Q3 Advertising", f"=F{QR['ads']}", "#,##0.000")
qd("ld_9m", "9M26 Launch & Development", f"=H{QR['launchDev']}", "#,##0.000")
qd("eg_q3", "2026Q3 Enterprise & Government", f"=F{QR['entGov']}", "#,##0.000")
qd("subs_q3", "2026Q3 期末消費訂戶（百萬）", f"=F{QR['subs']}", "0.00")
for col in "BCDEFGHIJ": Q.column_dimensions[col].width = 11
Q.column_dimensions["A"].width = 64; Q.column_dimensions["K"].width = 22; Q.column_dimensions["L"].width = 90
Q.freeze_panes = "B4"
if "m_cn" not in OVR: IN[f"E{IN_ROW['m_cn']}"] = f"=Q!B{QR['m_cn0']}"
if "cx_cn" not in OVR: IN[f"E{IN_ROW['cx_cn']}"] = f"=Q!B{QR['cx_cn0']}"
def QA(k, p):
    return {"25": f"Q!I{QR[k]}", "m25": f"Q!G{QR[k]}", "1H": f"Q!H{QR[k]}"}[p]

# =====================================================================================================
# Thesis：命題模組（SI 名目算力 GW × 每 GW 年營收；GW → SI 投資 → 折舊；自用 GW → 影子效益）
TH["A1"] = ("Thesis — 命題模組：SI 名目算力（IT 口徑 GW；2026-09-30 1.7）由 SI 投資季速 ÷ Tokenomics 每 GW 資本支出推進；對外出租 GW（× ext_sh）× 每 GW 年營收（k × Tokenomics 持有成本，"
            "k 由已簽合約月費算出的起始值收斂，情境軸，見 Seg 頁）→ SI 對外雲端服務子列；同一套 GW 推出 SI 投資、AI 折舊、營運成本；自用 GW → 讀法 2 影子效益")
TH["A2"] = ("三情境共用（情境軸是 k 與 Starlink 淨增，在 Seg 頁）。名目算力為 IT 口徑，與 Tokenomics Interface 第 1 列 IT 關鍵電力同口徑，不乘 PUE（審查第 3 條）；"
            "含對外出租、推定不含第三方雲（S6）。對外出租占比以 Customer B 衍生 72% 為起點，營收與 GW 同比例（審查第 4 條）")
T = {}
r = 4
TH.cell(r, 1, "A. 校準與起始值（單一數值，C 欄）").font = BOLD; r += 1
hdr(TH, r, ["項目", "單位", "數值"] + [""] * 10 + ["說明"]); r += 1
def tscal(key, label, unit, formula, fmt="0.000", note=""):
    global r
    TH.cell(r, 1, label); TH.cell(r, 2, unit); TH[f"C{r}"] = formula; TH[f"C{r}"].number_format = fmt; TH.cell(r, NOTE_C, note)
    dn(key, f"Thesis!$C${r}"); T[key] = r; r += 1
tscal("he0", "評價日機隊每 GW 年持有成本（Tokenomics IF_HoldEcon 依機隊占比加權）", "US$B/GW-年", "=mix0_h*he_h+mix0_b2*he_b2+mix0_b3*he_b3", "0.00")
tscal("opex0", "評價日機隊每 GW 年營運費用（IF_OpexGW 加權，不含折舊）", "US$B/GW-年", "=mix0_h*opx_h+mix0_b2*opx_b2+mix0_b3*opx_b3", "0.00")
tscal("rev_gw0", "校準季每 GW 年營收＝SI S&I × 4 ÷ 平均在役 GW（k0_cal＝2：2026Q2；其餘 2026Q3）", "US$B/GW-年", "=IF(k0_cal=2,ssi_q2*4/avg_gw_q2,ssi_q3*4/avg_gw_q3)", "0.00",
      "審查第 4 條：2026Q3 年化 ÷ 平均在役 GW 校準；對外出租營收與 GW 同比例，故＝對外每 GW 年營收。G4：k0 以 2026Q2 校準只在 Sens")
tscal("ct_rev_gw", "已簽合約每 GW 年營收＝合約月費合計 × 12 ÷（2026 年底名目算力 × 對外出租占比）", "US$B/GW-年", "=(ct_ant+ct_goog+ct_4th)*12/(gw_ye26*ext_sh)", "0.00", "v0.3：公司自己的合約；月費與年底算力同一時點（2026-12）；未含未具名客戶以外的小客戶與現貨")
tscal("k0", "起始倍數 k0＝每 GW 年營收 ÷ 評價日機隊持有成本（k0_cal＝4：已簽合約，基準；3、2：季實績；k0_ovr＞0 時用 G2 校準值，Sens 用）", "x", "=IF(k0_ovr>0,k0_ovr,IF(k0_cal=4,ct_rev_gw,rev_gw0)/he0)", "0.00", "S2 核心問題比值的起點（FY2028 比值見 Seg 頁各情境）")
tscal("rent_q3", "2026Q3 對外雲端服務營收（SI S&I × ext_sh）", "US$B", "=ext_sh*ssi_q3", "#,##0.000", "Customer B 衍生 5.028（事實總帳 cust.B.rev.2026q3）")
tscal("rent_9m", "9M26 對外雲端服務營收（(Q2＋Q3 SI S&I) × ext_sh；雲端服務自 Q2 開始）", "US$B", "=ext_sh*ssi_h2", "#,##0.000", "Customer B 9M 衍生 6.554")
tscal("nr_q3", "2026Q3 SI 其他收入（Grok／Cursor／X 訂閱、資料授權、API）", "US$B", "=ssi_q3-rent_q3", "#,##0.000", "含 Cursor 約 1.5 月 0.608")
tscal("m_so0", "SI 其他 EBITDA 率（2026Q3 校準：(SI 調整後 EBITDA − 對外出租 EBITDA) ÷ (SI 營收 − 對外出租)）", "%",
      "=(sie_q3-(rent_q3-ext_sh*avg_gw_q3*opex0/4))/(si_q3-rent_q3)", "0.0%", "對外出租 EBITDA＝營收 − 對外 GW × Tokenomics 營運費用；殘差含 Grok 訓練人力、評價日自用 GW 營運")
tscal("m_so", "SI 其他 EBITDA 率（預測期採用）", "%", "=m_so0+m_so_adj", "0.0%")
tscal("cxgw26", "每 GW 投資（2026 新增：GB300 錨 IT＋自建 × 機房）", "US$B/GW", "=cit_b3+selfb*cfac", "0.00", "Tokenomics IF_CapexIT｜GB300＋selfb × IF_CapexFacility")
tscal("cxgw27", "每 GW 投資（FY2027 新增世代組合：am_27 × GB300 錨 IT＋(1 − am_27) × VR200 錨 IT＋自建 × 機房）", "US$B/GW", "=am_27*cit_b3+(1-am_27)*cit_vr+selfb*cfac", "0.00",
      "v0.2.1：pace 分母（與 FY2027 SI 投資同一來源）→ FY2027 SI 投資＝4 × Q4 26 SI 投資（mgmt_gw27＝0 時）")
tscal("ppe_gw", "對照：PP&E（伺服器與網通＋資料中心基礎設施，2026-09-30）÷ 名目算力", "US$B/GW",
      f"=({fb('ppe.servers.20260930')}+{fb('ppe.dcInfra.20260930')})/gw_0", "0.00", "毛額 43.206＋6.333 ÷ 1.7；含 Hopper 舊機隊、機房可能部分租用 → 低於 Tokenomics")
r += 1
TH.cell(r, 1, "B. SI 名目算力（GW，期末；IT 口徑）— 依 Tokenomics 世代錨分桶").font = BOLD; r += 1
hdr(TH, r, MODEL_HDR); r += 1
TH_HDR = r - 1
BK = [("h", "Hopper 錨"), ("b2", "GB200 錨"), ("b3", "GB300 錨"), ("vr", "VR200 錨")]
MIX0 = {"h": "mix0_h", "b2": "mix0_b2", "b3": "mix0_b3", "vr": "0"}
def addmix(p, b):
    y = PY[p]
    if y == 2026: return {"b3": "1"}.get(b, "0")
    if y == 2027: return {"b3": "am_27", "vr": "(1-am_27)"}.get(b, "0")
    return {"vr": "1"}.get(b, "0")
def tput(key, label, unit, vals, fmt="#,##0.000", note=None, **kw):
    global r
    put(TH, r, label, unit, vals, fmt, note, **kw); T[key] = r; r += 1
ADDS_R = r; END_R = r + 5
_v = {"2H": "=gw_ye26-gw_0" if STAGE >= 5 else "=pace*0.25", 27: f"=IF(mgmt_gw27=1,gw27_mgmt-F{END_R},pace)", 28: "=pace", "26": f"=F{r}"}
for p in (29, 30, 31, 32):
    _v[p] = f"=pace+(g_tv*{COL[prevp(p)]}{END_R}-pace)*MIN(1,({PY[p]}-2028)/conv_mw)"
tput("adds", "SI 名目算力新增（FY2029 起收斂到 g × 期初 GW）", "GW", _v,
     note="Q4 26＝gw_ye26 − gw_0（G1 指引）；FY2027–28＝pace（G3／v0.2.1：4 × Q4 26 SI 投資 ÷ FY2027 世代組合每 GW 投資；mgmt_gw27＝1 時 FY2027＝13 − 2026 年底）；FY2029–32 線性收斂（同 Alphabet 修正一 F5）")
for b, nm in BK:
    v = {"1H": f"=gw_0*{MIX0[b]}"}
    for p in FC:
        v[p] = f"={COL[prevp(p)]}{r}+{COL[p]}{ADDS_R}*{addmix(p, b)}"
    v["26"] = f"=F{r}"
    tput(f"end_{b}", f"期末 GW：{nm}", "GW", v, note="評價日 1.7 GW × 機隊占比（mix0）；新增：2026 GB300 錨、2027 GB300／VR200 各半、2028 起 VR200 錨" if b == "h" else None)
assert r == END_R
tput("end", "期末 SI 名目算力", "GW", {p: "=" + "+".join(f"{COL[p]}{T['end_' + b]}" for b, _ in BK) for p in ["1H"] + FC + ["26"]}, bold=True)
for b, nm in BK:
    v = {p: f"=({COL[prevp(p)]}{T['end_' + b]}+{COL[p]}{T['end_' + b]})/2" for p in FC}
    tput(f"avg_{b}", f"平均在役 GW：{nm}", "GW", v)
tput("avg", "平均在役 GW", "GW", {p: "=" + "+".join(f"{COL[p]}{T['avg_' + b]}" for b, _ in BK) for p in FC})
tput("avg_ext", "平均在役 GW：對外出租（× ext_sh）", "GW", {p: f"={COL[p]}{T['avg']}*ext_sh" for p in FC})
tput("avg_int", "平均在役 GW：自用（×(1 − ext_sh)）", "GW", {p: f"={COL[p]}{T['avg']}*(1-ext_sh)" for p in FC})
SUMHE = lambda c: "+".join(f"{c}{T['avg_' + b]}*he_{b}" for b, _ in BK)
SUMOP = lambda c: "+".join(f"{c}{T['avg_' + b]}*opx_{b}" for b, _ in BK)
tput("he_fl", "在役機隊每 GW 年持有成本（IF_HoldEcon 依平均在役 GW 加權）", "US$B/GW-年", {p: f"=({SUMHE(COL[p])})/{COL[p]}{T['avg']}" for p in FC}, "0.00",
     note="k × 本列＝每 GW 年營收（Seg 頁）；S2 核心問題的分母")
tput("opx_fl", "在役機隊每 GW 年營運費用（IF_OpexGW 加權）", "US$B/GW-年", {p: f"=({SUMOP(COL[p])})/{COL[p]}{T['avg']}" for p in FC}, "0.00")
tput("ext_opex", "對外出租營運費用（對外 GW × 營運費用；含電費）", "US$B", {**{p: f"={COL[p]}{T['avg_ext']}*{COL[p]}{T['opx_fl']}*{LEN[p]}" for p in FC}, "26": f"=F{r}"}, "#,##0.00")
SUMOP0 = "+".join(f"$E${T['end_' + b]}*opx_{b}" for b, _ in BK)
tput("int_opex", "自用增量營運費用（相對評價日自用機隊；Tokenomics IF_OpexGW）", "US$B",
     {**{p: f"=(1-ext_sh)*(({SUMOP(COL[p])})-({SUMOP0}))*{LEN[p]}" for p in FC}, "26": f"=F{r}"}, "#,##0.00", note="評價日自用機隊的營運費用已在 2026Q3 校準的 SI 其他 EBITDA 率內")
r += 1
TH.cell(r, 1, "C. SI 投資（新增 GW × Tokenomics 每 GW 成本；汰換只換 IT；含以其他融資取得之 PP&E）").font = BOLD; r += 1
SUMADD = lambda p: "+".join(f"{addmix(p, b)}*cit_{b}" for b, _ in BK if b in ("b3", "vr"))
if STAGE >= 4:
    tput("q4cash", "Q4 26 SI 現金資本支出（G1：cx_q4 − Space − Connectivity 的 Q4 26 資本支出）", "US$B", {"2H": 0}, "#,##0.00",
         note="Space、Connectivity 取 Seg 頁情境 B 的 Q4 26（三情境相同）；SI 吸收指引的增量（Q3 法說：Q4 新增容量）")
    dn("q4cash", f"Thesis!$F${T['q4cash']}")
    tput("q4inv", "Q4 26 SI 投資（＝現金資本支出 ÷ (1 − fin_sh)；含以其他融資取得 PP&E）", "US$B", {"2H": f"=F{r - 1}/(1-fin_sh)"}, "#,##0.00")
    tput("q4sh", "  對照：Q4 26 隱含 SI 占合併資本支出（9M26 為 83.2%）", "%", {"2H": f"=F{T['q4cash']}/cx_q4"}, "0.0%")
    _q4 = lambda part: f"=F{T['q4inv']}*{part}/(cit_b3+selfb*cfac)"
    tput("cx_it", "SI IT 投資（成長）", "US$B", {**{p: f"={COL[p]}{T['adds']}*({SUMADD(p)})" for p in FC}, "2H": _q4("cit_b3"), "26": f"=F{r}"}, "#,##0.00",
         note="Q4 26＝Q4 SI 投資按 Tokenomics IT：機房比例拆分（G1）；FY2027 起＝新增 GW × 每 GW 成本")
    tput("cx_fac", "SI 機房投資（自建比例 × IF_CapexFacility）", "US$B", {**{p: f"={COL[p]}{T['adds']}*selfb*cfac" for p in FC}, "2H": _q4("selfb*cfac"), "26": f"=F{r}"}, "#,##0.00")
else:
    tput("cx_it", "SI IT 投資（成長）", "US$B", {**{p: f"={COL[p]}{T['adds']}*({SUMADD(p)})" for p in FC}, "26": f"=F{r}"}, "#,##0.00")
    tput("cx_fac", "SI 機房投資（自建比例 × IF_CapexFacility）", "US$B", {**{p: f"={COL[p]}{T['adds']}*selfb*cfac" for p in FC}, "26": f"=F{r}"}, "#,##0.00")
tput("retire", "汰換 GW（6 年前上線，換成 VR200 錨 IT）", "GW", {"2H": 0, 27: 0, 28: 0, 29: 0, 30: "=gw_ye24", 31: "=gw_ye25-gw_ye24", 32: f"=gw_0-gw_ye25+F{T['adds']}", "26": f"=F{r}"},
     note="IT 壽命 6 年：2024 年底在役 → 2030 汰換，以此類推；汰換後 GW 照常在役")
tput("cx_ref", "SI 汰換投資（只含 IT）", "US$B", {**{p: f"={COL[p]}{T['retire']}*cit_vr" for p in FC}, "26": f"=F{r}"}, "#,##0.00")
tput("si_inv", "SI 投資合計（現金資本支出＋以其他融資取得）", "US$B", {**{p: f"={COL[p]}{T['cx_it']}+{COL[p]}{T['cx_fac']}+{COL[p]}{T['cx_ref']}" for p in FC}, "1H": f"={QA('capex_si', '1H')}+ppefin_9m",
     "26": f"=E{r}+F{r}"}, "#,##0.00", bold=True, note="9M26＝SI 資本支出 39.995＋以其他融資取得 3.921（推定全屬 SI）")
tput("si_cash", "  其中：SI 現金資本支出（×(1 − fin_sh)）", "US$B", {**{p: f"={COL[p]}{T['si_inv']}*(1-fin_sh)" for p in FC}, "1H": "=" + QA("capex_si", "1H"), "26": f"=E{r}+F{r}"}, "#,##0.00")
tput("si_fin", "  其中：以其他融資取得 PP&E（× fin_sh；非現金）", "US$B", {**{p: f"={COL[p]}{T['si_inv']}*fin_sh" for p in FC}, "1H": "=ppefin_9m", "26": f"=E{r}+F{r}"}, "#,##0.00")
tput("inv_gw", "  對照：SI 投資 ÷ 新增 GW", "US$B/GW", {p: f"=IF({COL[p]}{T['adds']}>0,({COL[p]}{T['cx_it']}+{COL[p]}{T['cx_fac']})/{COL[p]}{T['adds']},0)" for p in FC}, "0.00")
if STAGE >= 4:
    tput("inv27chk", "  對照：FY2027 SI 投資 ÷ (4 × Q4 26 SI 投資) − 1（v0.2.1：基準應為 0；管理層路徑案不適用）", "%", {27: f"=H{T['si_inv']}/(4*F{T['q4inv']})-1"}, "0.00%")
r += 1
TH.cell(r, 1, "D. 新增 AI 折舊（在建工程與新增投資依年限直線攤提；評價日在役資產的折舊見 E 節基礎折舊）").font = BOLD; r += 1
tput("cip_it", "在建工程轉入（SI）：IT（2026 年度批次）", "US$B", {"2H": "=cip_0*cip_si*cip_it"}, "#,##0.00", note="同 Alphabet 修正三：在建工程為已付資產，照時程折舊、不另增 GW（判斷題）")
tput("cip_fac", "在建工程轉入（SI）：機房", "US$B", {"2H": "=cip_0*cip_si*(1-cip_it)"}, "#,##0.00")
tput("v_it", "IT 批次金額（成長＋汰換）", "US$B", {p: f"={COL[p]}{T['cx_it']}+{COL[p]}{T['cx_ref']}" for p in FC}, "#,##0.00")
tput("v_fac", "機房批次金額", "US$B", {p: f"={COL[p]}{T['cx_fac']}" for p in FC}, "#,##0.00")
def depf(amt, age, life):
    a = f"({age})"
    return f"{amt}/{life}*IF({a}<0,0,IF({a}=0,phi_0,IF({a}<{life},1,IF({a}={life},1-phi_0,0))))"
def dep_row(srcs, life, lenq=True):
    out = {}
    for p in FC:
        terms = [depf(a, PY[p] - vy, life) for a, vy in srcs if PY[p] >= vy]
        out[p] = "=(" + "+".join(terms) + ")" + ("*0.25" if (p == "2H" and lenq) else "")
    return out
it_src = [(f"$F${T['cip_it']}", 2026)] + [(f"${COL[p]}${T['v_it']}", PY[p]) for p in FC]
fac_src = [(f"$F${T['cip_fac']}", 2026)] + [(f"${COL[p]}${T['v_fac']}", PY[p]) for p in FC]
d = dep_row(it_src, "life_it"); d["26"] = f"=F{r}"; tput("da_it", "新增 AI 折舊：IT", "US$B", d, "#,##0.00", note="Q4 26 欄＝年折舊 × 0.25")
d = dep_row(fac_src, "life_fac"); d["26"] = f"=F{r}"; tput("da_fac", "新增 AI 折舊：機房", "US$B", d, "#,##0.00")
tput("da_ai", "新增 AI 折舊合計", "US$B", {p: f"={COL[p]}{T['da_it']}+{COL[p]}{T['da_fac']}" for p in FC + ["26"]}, "#,##0.00", bold=True)
tput("da_ext", "  其中：對外（× ext_sh）", "US$B", {p: f"={COL[p]}{T['da_ai']}*ext_sh" for p in FC + ["26"]}, "#,##0.00")
tput("da_int", "  其中：自用（×(1 − ext_sh)）", "US$B", {p: f"={COL[p]}{T['da_ai']}*(1-ext_sh)" for p in FC + ["26"]}, "#,##0.00")
r += 1
TH.cell(r, 1, "E. SI 評價日在役資產的基礎折舊（隨期初機隊汰換遞減）").font = BOLD; r += 1
_ret = T["retire"]
_cv = {"2H": f"=mid*F{_ret}"}
for p in ANN:
    prev_cols = [COL[q] for q in FC if PY[q] < PY[p]]
    _cv[p] = "=" + "+".join(f"{c}{_ret}" for c in prev_cols) + f"+mid*{COL[p]}{_ret}"
_cv["26"] = f"=F{r}"
tput("cumret", "累計已汰換的期初機隊 GW（當年以半年計）", "GW", _cv)
tput("dpi0", "期初機隊每 GW IT 年折舊（Tokenomics IF_DeprIT 依期初占比加權）", "US$B/GW-年", {"1H": "=mix0_h*dpi_h+mix0_b2*dpi_b2+mix0_b3*dpi_b3"}, "0.000")
tput("da_b", "SI 基礎折舊＝da_si0 − MIN(da_si0 × IT 占比, 累計汰換 GW × 每 GW IT 折舊)", "US$B",
     {**{p: f"=(da_si0-MIN(da_si0*it_sh_da,{COL[p]}{T['cumret']}*$E${T['dpi0']}))*{LEN[p]}" for p in FC}, "26": f"=F{r}"}, "#,##0.00",
     note="2026Q3 SI 折舊攤銷 2.473 × 4（含 X 無形資產攤銷）；期初機隊汰換後由新購 IT 折舊取代")
r += 1
TH.cell(r, 1, "F. 自用 AI（讀法 2 影子效益：自用增量 GW × Tokenomics 持有成本，k＝1；非財報營收）").font = BOLD; r += 1
SUMHE0 = "(" + "+".join(f"$E${T['end_' + b]}*he_{b}" for b, _ in BK) + ")"
tput("shadow", "自用 AI 影子效益（自用增量 GW × IF_HoldEcon）", "US$B",
     {**{p: f"=(1-ext_sh)*(({SUMHE(COL[p])})-{SUMHE0})*{LEN[p]}" for p in FC}, "26": f"=F{r}"}, "#,##0.00",
     note="原則第 7 節讀法 2：只進評價口徑（PL「營業利益（評價口徑）」、Val）；營收列與分部對帳不動")
tput("int_cost", "自用 AI 增量成本（營運＋自用新增折舊）", "US$B", {p: f"={COL[p]}{T['int_opex']}+{COL[p]}{T['da_int']}" for p in FC + ["26"]}, "#,##0.00")
tput("sh_vs", "  影子效益 ÷ 自用 AI 增量成本", "x", {p: f"=IF({COL[p]}{T['int_cost']}>0,{COL[p]}{T['shadow']}/{COL[p]}{T['int_cost']},0)" for p in FC}, "0.00",
     note="接近 1＝價值中性（持有成本以 10% 資金成本回收資本）")
widths(TH)
TH.freeze_panes = "C4"

# =====================================================================================================
# Seg：營收分部層（三情境各一完整區塊）
SG["A1"] = ("Seg — 營收分部層：官方分部 Space（Launch Services、Launch & Development）、Connectivity（Consumer、Enterprise & Government）、SI（Advertising、SI Solutions & Infrastructure）；"
            "SI S&I 之下的命題子列＝SI 對外雲端服務＋Grok／Cursor／X 訂閱、資料授權與 API（子列合計＝SI S&I）。情境軸：SI 每 GW 年營收的 k（FY2030 到達）與 Starlink 消費訂戶淨增")
SG["A2"] = ("成長路徑：起始年增＝9M26 對 9M25 年增（Q 頁；近四季年增需 9M2024，未揭露，G5 維持），FY2030 收斂到長期值（conv_n）。Space＝客戶發射 × 每次收入＋發射與開發；"
            "Connectivity＝平均消費訂戶 × ARPU × 3 × 係數（含 Kits）＋企業與政府；SI 對外出租＝對外 GW × k × 持有成本（Thesis）；SI 其他以 Q4 26 備考全季（含 Cursor 全季）為基期")
SCN = {"A": ("k30_A", "nadd_A", "情境 A（算力租金維持高檔、Starlink 增長快）"), "B": ("k30_B", "nadd_B", "情境 B（租金向持有成本部分收斂；基準）"),
       "C": ("k30_C", "nadd_C", "情境 C（租金收斂到持有成本、Starlink 增長放緩）")}
SR = {s: {} for s in "ABC"}
r = 4
def gpath(g0, gl):
    return {**{"2H": f"={g0}"}, **{p: f"={g0}+({gl}-{g0})*MIN(1,({PY[p]}-2026)/conv_n)" for p in ANN}}
def sput(s, key, label, unit, vals, fmt="#,##0.000", note=None, **kw):
    global r
    put(SG, r, label, unit, vals, fmt, note, **kw); SR[s][key] = r; r += 1
for s in "ABC":
    kk, nn, title = SCN[s]
    SG.cell(r, 1, title).font = BOLD; SG.cell(r, 1).fill = SUB; r += 1
    hdr(SG, r, MODEL_HDR); r += 1
    R = SR[s]
    # --- SI ---
    sput(s, "k", "  k＝每 GW 年營收 ÷ 持有成本（Q4 26＝校準 k0，FY2030＝情境值）", "x", {**{"2H": "=k0"}, **{p: f"=k0+({kk}-k0)*MIN(1,({PY[p]}-2026)/conv_k)" for p in ANN}}, "0.00")
    sput(s, "rev_gw", "  對外每 GW 年營收＝k × 在役機隊持有成本", "US$B/GW-年", {p: f"={COL[p]}{R['k']}*Thesis!{COL[p]}{T['he_fl']}" for p in FC}, "0.00")
    v = {"1H": "=Thesis!C{0}".format(T["rent_9m"])}
    for p in FC: v[p] = f"=Thesis!{COL[p]}{T['avg_ext']}*{COL[p]}{R['rev_gw']}*{LEN[p]}"
    v["26"] = f"=E{r}+F{r}"
    sput(s, "rent", "SI 對外雲端服務（命題子列）", "US$B", v, note="對外 GW × 每 GW 年營收；9M26＝(Q2＋Q3 SI S&I) × ext_sh（Customer B 衍生）")
    sput(s, "g_nr", "  SI 其他收入年增", "%", {**{p: f"=g27_nr+(gl_nr-g27_nr)*MIN(1,({PY[p]}-2027)/(conv_n-1))" for p in ANN}}, "0.0%", "FY2027＝g27_nr（以 Q4 26 備考年化為基期），FY2030 收斂到 gl_nr")
    v = {"1H": f"={QA('ssi', '1H')}-E{R['rent']}", "2H": "=nr_q3+cur_pf", 27: f"=F{r}*4*(1+H{R['g_nr']})^0.625", "26": f"=E{r}+F{r}"}
    for p in ANN[1:]: v[p] = f"={COL[prevfy(p)]}{r}*(1+{COL[p]}{R['g_nr']})"
    sput(s, "nr", "Grok／Cursor／X 訂閱、資料授權與 API（命題子列）", "US$B", v, note="Q4 26＝2026Q3 值＋Cursor 備考補足（審查第 8 條：以備考全季為起點）；FY2027＝Q4 26 × 4 ×(1＋年增)^0.625")
    v = {p: "=" + QA("ssi", p) for p in ("m25", "1H")}
    for p in FC: v[p] = f"={COL[p]}{R['rent']}+{COL[p]}{R['nr']}"
    v["26"] = f"=E{r}+F{r}"
    sput(s, "ssi", "SI Solutions & Infrastructure", "US$B", v, bold=True)
    sput(s, "g_ads", "  Advertising 年增", "%", gpath("g0_ads", "gl_ads"), "0.0%", "起點＝9M 年增（Q 頁），FY2030 收斂到 gl_ads")
    v = {p: "=" + QA("ads", p) for p in ("m25", "1H")}
    v["2H"] = f"=ads_q3*(1+F{R['g_ads']})^0.25"; v["26"] = f"=E{r}+F{r}"
    for p in ANN: v[p] = f"={COL[prevfy(p)]}{r}*(1+{COL[p]}{R['g_ads']})"
    sput(s, "ads", "Advertising", "US$B", v, bold=True)
    v = {p: "=" + QA("si", p) for p in HIST}
    for p in FC: v[p] = f"={COL[p]}{R['ads']}+{COL[p]}{R['ssi']}"
    v["26"] = f"=E{r}+F{r}"
    sput(s, "si", "SI (Super Intelligence; formerly AI)", "US$B", v, bold=True, fill=SUB)
    # --- Space ---
    sput(s, "nl", "  客戶發射次數", "次", {"1H": "=" + QA("nlc", "1H"), "2H": "=nl_q4", 27: "=nl_27", **{p: f"={COL[prevfy(p)]}{r}*(1+g_nl)" for p in ANN[1:]}, "26": f"=E{r}+F{r}"}, "0.0")
    sput(s, "rpl", "  每次客戶發射收入", "US$B／次", {"1H": "=rpl0", "2H": "=rpl0", **{p: f"=rpl0*(1+g_rpl)^({PY[p]}-2026)" for p in ANN}}, "0.0000")
    v = {p: "=" + QA("launchSvc", p) for p in ("m25", "1H")}
    for p in FC: v[p] = f"={COL[p]}{R['nl']}*{COL[p]}{R['rpl']}"
    v["26"] = f"=E{r}+F{r}"
    sput(s, "lsv", "Launch Services", "US$B", v, bold=True)
    sput(s, "g_ld", "  Launch & Development 年增", "%", gpath("g0_ld", "gl_ld"), "0.0%")
    v = {p: "=" + QA("launchDev", p) for p in ("m25", "1H")}
    v["2H"] = f"=ld_9m/3*(1+F{R['g_ld']})^0.25"; v["26"] = f"=E{r}+F{r}"
    for p in ANN: v[p] = f"={COL[prevfy(p)]}{r}*(1+{COL[p]}{R['g_ld']})"
    sput(s, "ldv", "Launch & Development", "US$B", v, bold=True, note="Q4 26＝9M26 季均 ×(1＋年增)^0.25（里程碑收入不規則）")
    v = {p: "=" + QA("space", p) for p in HIST}
    for p in FC: v[p] = f"={COL[p]}{R['lsv']}+{COL[p]}{R['ldv']}"
    v["26"] = f"=E{r}+F{r}"
    sput(s, "space", "Space", "US$B", v, bold=True, fill=SUB)
    # --- Connectivity ---
    v = {"1H": "=subs_q3", "2H": "=E{0}+nadd_q4".format(r), 27: f"=F{r}+{nn}"}
    for p in ANN[1:]: v[p] = f"={COL[prevp(p)]}{r}+{nn}*(1-nadd_dec)^({PY[p]}-2027)"
    sput(s, "subs", "  Starlink 消費訂戶（期末，百萬）", "百萬", v, "0.00")
    sput(s, "subs_avg", "  平均消費訂戶", "百萬", {p: f"=({COL[prevp(p)]}{R['subs']}+{COL[p]}{R['subs']})/2" for p in FC}, "0.00")
    sput(s, "arpu", "  消費 ARPU（美元／月）", "US$", {"2H": "=arpu0*(1+g_arpu)^0.25", **{p: f"=arpu0*(1+g_arpu)^({PY[p]}+0.5-2026.75)" for p in ANN}}, "0.00")
    v = {p: "=" + QA("consumer", p) for p in ("m25", "1H")}
    for p in FC: v[p] = f"={COL[p]}{R['subs_avg']}*{COL[p]}{R['arpu']}/1000*12*{LEN[p]}*uplift"
    v["26"] = f"=E{r}+F{r}"
    sput(s, "cons", "Consumer", "US$B", v, bold=True, note="平均訂戶 × ARPU × 月數 × uplift（2026Q3 校準，含 Kits）")
    sput(s, "g_eg", "  Enterprise & Government 年增", "%", gpath("g0_eg+g0_eg_adj", "gl_eg"), "0.0%", "起點＝9M 年增 +70%（Q 頁），FY2030 收斂到 gl_eg")
    v = {p: "=" + QA("entGov", p) for p in ("m25", "1H")}
    v["2H"] = f"=eg_q3*(1+F{R['g_eg']})^0.25"; v["26"] = f"=E{r}+F{r}"
    for p in ANN: v[p] = f"={COL[prevfy(p)]}{r}*(1+{COL[p]}{R['g_eg']})"
    sput(s, "eg", "Enterprise & Government", "US$B", v, bold=True)
    v = {p: "=" + QA("conn", p) for p in HIST}
    for p in FC: v[p] = f"={COL[p]}{R['cons']}+{COL[p]}{R['eg']}"
    v["26"] = f"=E{r}+F{r}"
    sput(s, "conn", "Connectivity", "US$B", v, bold=True, fill=SUB)
    v = {p: "=" + QA("rev", p) for p in HIST}
    for p in FC: v[p] = f"={COL[p]}{R['space']}+{COL[p]}{R['conn']}+{COL[p]}{R['si']}"
    v["26"] = f"=E{r}+F{r}"
    sput(s, "rev", "合併營收", "US$B", v, bold=True)
    P2 = ["m25", "1H"] + FC + ["26"]
    sput(s, "chk1", "檢查：Space 子列合計 − Space", "US$B", {p: f"={COL[p]}{R['lsv']}+{COL[p]}{R['ldv']}-{COL[p]}{R['space']}" for p in P2}, "0.000")
    sput(s, "chk2", "檢查：Connectivity 子列合計 − Connectivity", "US$B", {p: f"={COL[p]}{R['cons']}+{COL[p]}{R['eg']}-{COL[p]}{R['conn']}" for p in P2}, "0.000")
    sput(s, "chk3", "檢查：SI 子列合計 − SI", "US$B", {p: f"={COL[p]}{R['ads']}+{COL[p]}{R['ssi']}-{COL[p]}{R['si']}" for p in P2}, "0.000")
    sput(s, "chk4", "檢查：SI S&I 命題子列合計 − SI Solutions & Infrastructure", "US$B", {p: f"={COL[p]}{R['rent']}+{COL[p]}{R['nr']}-{COL[p]}{R['ssi']}" for p in ["1H"] + FC + ["26"]}, "0.000")
    sput(s, "chk5", "檢查：分部合計 − 合併營收", "US$B", {p: f"={COL[p]}{R['space']}+{COL[p]}{R['conn']}+{COL[p]}{R['si']}-{COL[p]}{R['rev']}" for p in YK}, "0.000")
    sput(s, "chk6", "檢查：實績欄合併營收 − Q 頁", "US$B", {p: f"={COL[p]}{R['rev']}-{QA('rev', p)}" for p in HIST}, "0.000")
    sput(s, "s2", "S2 核心問題：SI 每 GW 年營收 ÷ Tokenomics 每 GW 年持有成本（＝k）", "x", {p: f"={COL[p]}{R['k']}" for p in FC}, "0.00",
         note="工作單 S2：與 OpenAI PxQ 頁同口徑；FY2028 欄＝k 假設路徑（k0 → 情境值，conv_k 年）的內插值，不是模型產出（> 1＝租金高於打平持有成本）")
    # 非 AI 資本支出與折舊
    sput(s, "cxp_sp", "  Space 資本支出占營收", "%", {**{"2H": "=cx_sp0"}, **{p: f"=cx_sp0+(cx_spl-cx_sp0)*MIN(1,({PY[p]}-2026)/conv_n)" for p in ANN}}, "0.0%")
    sput(s, "cx_sp", "資本支出：Space", "US$B", {**{p: f"={COL[p]}{R['space']}*{COL[p]}{R['cxp_sp']}" for p in FC}, "26": f"=F{r}"})
    sput(s, "cx_cn", "資本支出：Connectivity（營收 × cx_cn）", "US$B", {**{p: f"={COL[p]}{R['conn']}*cx_cn" for p in FC}, "26": f"=F{r}"})
    d = dep_row([(f"${COL[p]}${R['cx_sp']}", PY[p]) for p in FC], "life_sp"); d["26"] = f"=F{r}"
    sput(s, "dn_sp", "新增折舊：Space（年限 life_sp）", "US$B", d)
    d = dep_row([(f"${COL[p]}${R['cx_cn']}", PY[p]) for p in FC], "life_cn"); d["26"] = f"=F{r}"
    sput(s, "dn_cn", "新增折舊：Connectivity（年限 life_cn）", "US$B", d)
    r += 1
widths(SG)
SG.freeze_panes = "C4"
if STAGE >= 4:
    TH[f"F{T['q4cash']}"] = f"=cx_q4-Seg!F{SR['B']['cx_sp']}-Seg!F{SR['B']['cx_cn']}"

# =====================================================================================================
# PL：分部營收 → 分部調整後 EBITDA − 折舊 − 股權報酬 → 分部營業利益 → 合併 → 業外 → 稅 → EPS（三情境）
PL["A1"] = ("PL — 分部營收 → 分部調整後 EBITDA（公司定義，不含 SBC）− 折舊攤銷 − 股權報酬（含 Cursor 收購後服務期獎酬）→ 分部營業利益 → 合併 → 利息 → 稅 → 淨利 → EPS（三情境；US$B，EPS 美元）。"
            "實績欄 FY2025A（424B4 原文；分部營收、營業利益、調整後 EBITDA）、9M25A、9M26A 取自 Q 頁；FY2026E＝9M 實績＋Q4 模型（Q4 資本支出與年底 GW 依 Q3 法說指引，G1）")
PL["A2"] = ("分部調整後 EBITDA：Space＝營收 × 利益率（9M26 −5.9% → FY2030 m_spl）；Connectivity＝營收 × m_cn（9M26）；SI＝對外出租營收 − 對外 GW 營運費用（Tokenomics）＋SI 其他收入 × m_so（2026Q3 校準）"
            " − 自用增量營運費用。折舊：Space／Connectivity 基礎折舊（2026Q3 × 4，直線遞減到 0）＋新增資本支出折舊；SI＝基礎折舊（汰換遞減）＋新增 AI 折舊。三分部合計＝合併（無公司層級調節項）")
PR_ = {s: {} for s in "ABC"}
r = 4
PL.cell(r, 1, "分部對帳彙總（三情境 × 全部年度取絕對值最大者；實績欄同列）").font = BOLD; r += 1
hdr(PL, r, MODEL_HDR); r += 1
SUMROW = r; r += 7
def pput(s, key, label, unit, vals, fmt="#,##0.000", note=None, **kw):
    global r
    put(PL, r, label, unit, vals, fmt, note, **kw); PR_[s][key] = r; r += 1
def tmid(p): return "2026.875" if p == "2H" else f"{PY[p]}.5"
for s in "ABC":
    R = SR[s]; P = PR_[s]
    PL.cell(r, 1, SCN[s][2]).font = BOLD; PL.cell(r, 1).fill = SUB; r += 1
    hdr(PL, r, MODEL_HDR); r += 1
    ref = lambda k: {p: f"=Seg!{COL[p]}{R[k]}" for p in YK if SG[f"{COL[p]}{R[k]}"].value is not None}
    pput(s, "lsv", "Launch Services", "US$B", ref("lsv"))
    pput(s, "ldv", "Launch & Development", "US$B", ref("ldv"))
    pput(s, "space", "Space", "US$B", ref("space"), bold=True, fill=SUB)
    pput(s, "cons", "Consumer", "US$B", ref("cons"))
    pput(s, "eg", "Enterprise & Government", "US$B", ref("eg"))
    pput(s, "conn", "Connectivity", "US$B", ref("conn"), bold=True, fill=SUB)
    pput(s, "ads", "Advertising", "US$B", ref("ads"))
    pput(s, "rent", "SI 對外雲端服務（命題子列）", "US$B", ref("rent"))
    pput(s, "nr", "Grok／Cursor／X 訂閱、資料授權與 API（命題子列）", "US$B", ref("nr"))
    pput(s, "ssi", "SI Solutions & Infrastructure", "US$B", ref("ssi"))
    pput(s, "si", "SI (Super Intelligence; formerly AI)", "US$B", ref("si"), bold=True, fill=SUB)
    pput(s, "rev", "合併營收", "US$B", ref("rev"), bold=True)
    pput(s, "g", "  合併營收年增", "%", {p: f"={COL[p]}{P['rev']}/{COL[q]}{P['rev']}-1" for p, q in (("1H", "m25"), ("26", "25"), (27, "26"), (28, 27), (29, 28), (30, 29), (31, 30), (32, 31))}, "0.0%")
    P2 = ["m25", "1H"] + FC + ["26"]
    pput(s, "chk1", "檢查：Space 子列合計 − Space", "US$B", {p: f"={COL[p]}{P['lsv']}+{COL[p]}{P['ldv']}-{COL[p]}{P['space']}" for p in P2}, "0.000")
    pput(s, "chk2", "檢查：Connectivity 子列合計 − Connectivity", "US$B", {p: f"={COL[p]}{P['cons']}+{COL[p]}{P['eg']}-{COL[p]}{P['conn']}" for p in P2}, "0.000")
    pput(s, "chk3", "檢查：SI 子列合計 − SI", "US$B", {p: f"={COL[p]}{P['ads']}+{COL[p]}{P['ssi']}-{COL[p]}{P['si']}" for p in P2}, "0.000")
    pput(s, "chk3b", "檢查：SI S&I 命題子列合計 − SI Solutions & Infrastructure", "US$B", {p: f"={COL[p]}{P['rent']}+{COL[p]}{P['nr']}-{COL[p]}{P['ssi']}" for p in ["1H"] + FC + ["26"]}, "0.000")
    pput(s, "chk4", "檢查：分部合計 − 合併營收", "US$B", {p: f"={COL[p]}{P['space']}+{COL[p]}{P['conn']}+{COL[p]}{P['si']}-{COL[p]}{P['rev']}" for p in YK}, "0.000")
    # 分部調整後 EBITDA
    pput(s, "msp", "  Space 調整後 EBITDA 率（9M26 → FY2030 m_spl）", "%", {**{"2H": "=m_sp0"}, **{p: f"=m_sp0+(m_spl-m_sp0)*MIN(1,({PY[p]}-2026)/conv_n)" for p in ANN}}, "0.0%")
    v = {p: "=" + QA("adjEbitda_space", p) for p in HIST}
    for p in FC: v[p] = f"={COL[p]}{P['space']}*{COL[p]}{P['msp']}"
    v["26"] = f"=E{r}+F{r}"
    pput(s, "e_sp", "Space 分部調整後 EBITDA", "US$B", v)
    v = {p: "=" + QA("adjEbitda_conn", p) for p in HIST}
    for p in FC: v[p] = f"={COL[p]}{P['conn']}*m_cn"
    v["26"] = f"=E{r}+F{r}"
    pput(s, "e_cn", "Connectivity 分部調整後 EBITDA", "US$B", v)
    pput(s, "e_rent", "  SI 對外出租 EBITDA（營收 − 對外 GW × Tokenomics 營運費用）", "US$B", {**{p: f"={COL[p]}{P['rent']}-Thesis!{COL[p]}{T['ext_opex']}" for p in FC}, "26": f"=F{r}"})
    pput(s, "e_oth", "  SI 其他 EBITDA（(SI 其他收入＋廣告) × m_so − 自用增量營運費用）", "US$B",
         {**{p: f"=({COL[p]}{P['nr']}+{COL[p]}{P['ads']})*m_so-Thesis!{COL[p]}{T['int_opex']}" for p in FC}, "26": f"=F{r}"})
    v = {p: "=" + QA("adjEbitda_si", p) for p in HIST}
    for p in FC: v[p] = f"={COL[p]}{P['e_rent']}+{COL[p]}{P['e_oth']}"
    v["26"] = f"=E{r}+F{r}"
    pput(s, "e_si", "SI 分部調整後 EBITDA", "US$B", v)
    pput(s, "ebitda", "合併調整後 EBITDA（分部合計）", "US$B", {p: f"={COL[p]}{P['e_sp']}+{COL[p]}{P['e_cn']}+{COL[p]}{P['e_si']}" for p in YK})
    # 折舊攤銷
    v = {p: "=" + QA("da_space", p) for p in ("m25", "1H")}
    for p in FC: v[p] = f"=da_sp0*{LEN[p]}*MAX(0,1-({tmid(p)}-t_val)/rem_sp)+Seg!{COL[p]}{R['dn_sp']}"
    v["26"] = f"=E{r}+F{r}"
    pput(s, "d_sp", "Space 折舊攤銷（基礎遞減＋新增）", "US$B", v)
    v = {p: "=" + QA("da_conn", p) for p in ("m25", "1H")}
    for p in FC: v[p] = f"=da_cn0*{LEN[p]}*MAX(0,1-({tmid(p)}-t_val)/rem_cn)+Seg!{COL[p]}{R['dn_cn']}"
    v["26"] = f"=E{r}+F{r}"
    pput(s, "d_cn", "Connectivity 折舊攤銷（基礎遞減＋新增）", "US$B", v)
    v = {p: "=" + QA("da_si", p) for p in ("m25", "1H")}
    for p in FC: v[p] = f"=Thesis!{COL[p]}{T['da_b']}+Thesis!{COL[p]}{T['da_ai']}"
    v["26"] = f"=E{r}+F{r}"
    pput(s, "d_si", "SI 折舊攤銷（基礎＋新增 AI）", "US$B", v)
    pput(s, "da", "折舊攤銷合計", "US$B", {p: f"={COL[p]}{P['d_sp']}+{COL[p]}{P['d_cn']}+{COL[p]}{P['d_si']}" for p in ["m25", "1H"] + FC + ["26"]})
    pput(s, "da_ai", "  其中：新增 AI 折舊", "US$B", {**{p: f"=Thesis!{COL[p]}{T['da_ai']}" for p in FC}, "26": f"=F{r}"})
    # 股權報酬
    for sg, key in (("space", "s_sp"), ("conn", "s_cn"), ("si", "s_si")):
        v = {p: "=" + QA("sbc_" + sg, p) for p in ("m25", "1H")}
        for p in FC: v[p] = f"={COL[p]}{P[sg]}*sbcr_{sg}"
        v["26"] = f"=E{r}+F{r}"
        pput(s, key, {"space": "Space", "conn": "Connectivity", "si": "SI"}[sg] + " 股權報酬（一般；營收 × 2026Q3 比率）", "US$B", v)
    v = {"m25": 0, "1H": f"={QA('sbcAcq_si', '1H')}+{QA('acq_si', '1H')}+{QA('restr_si', '1H')}+{QA('imp_sp', '1H')}",
         "2H": "=sbc_cur_left/sbc_cur_yrs*0.25", 27: "=sbc_cur_left/sbc_cur_yrs", 28: "=sbc_cur_left/sbc_cur_yrs", 29: "=MAX(0,sbc_cur_left-2.25*sbc_cur_left/sbc_cur_yrs)", 30: 0, 31: 0, 32: 0, "26": f"=E{r}+F{r}"}
    pput(s, "s_acq", "SI 收購相關股權報酬（Cursor）與其他調節項（收購成本、重組、減損）", "US$B", v,
         note="預測期只有 Cursor 收購後服務期獎酬（直線攤到 2029-06）；9M25 的重組與減損另含在下方實績差額")
    pput(s, "sbc", "股權報酬與其他調節合計", "US$B", {p: f"={COL[p]}{P['s_sp']}+{COL[p]}{P['s_cn']}+{COL[p]}{P['s_si']}+{COL[p]}{P['s_acq']}" for p in ["m25", "1H"] + FC + ["26"]})
    # 分部營業利益
    for sg, key, e, d_, s_, extra in (("space", "oi_sp", "e_sp", "d_sp", "s_sp", ""), ("conn", "oi_cn", "e_cn", "d_cn", "s_cn", ""), ("si", "oi_si", "e_si", "d_si", "s_si", "s_acq")):
        v = {p: "=" + QA("ebit_" + sg, p) for p in HIST}
        for p in FC: v[p] = f"={COL[p]}{P[e]}-{COL[p]}{P[d_]}-{COL[p]}{P[s_]}" + (f"-{COL[p]}{P[extra]}" if extra else "")
        v["26"] = f"=E{r}+F{r}"
        pput(s, key, {"space": "Space", "conn": "Connectivity", "si": "SI"}[sg] + " 分部營業利益", "US$B", v, bold=True)
    pput(s, "oi_seg", "分部營業利益合計", "US$B", {p: f"={COL[p]}{P['oi_sp']}+{COL[p]}{P['oi_cn']}+{COL[p]}{P['oi_si']}" for p in YK})
    v = {p: "=" + QA("ebit_tot", p) for p in HIST}
    for p in FC: v[p] = f"={COL[p]}{P['ebitda']}-{COL[p]}{P['da']}-{COL[p]}{P['sbc']}"
    v["26"] = f"=E{r}+F{r}"
    pput(s, "oi", "合併營業利益", "US$B", v, bold=True, fill=SUB, note="預測期＝合併調整後 EBITDA − 折舊攤銷 − 股權報酬與調節（與分部合計獨立計算）")
    pput(s, "chk5", "檢查：分部營業利益合計 − 合併營業利益", "US$B", {p: f"={COL[p]}{P['oi_seg']}-{COL[p]}{P['oi']}" for p in YK}, "0.000")
    pput(s, "shadow", "自用 AI 影子效益（讀法 2；非財報營收）", "US$B", {**{p: f"=Thesis!{COL[p]}{T['shadow']}" for p in FC}, "26": f"=F{r}"})
    pput(s, "oiv", "營業利益（評價口徑；讀法 2 含影子效益）", "US$B", {**{p: f"={COL[p]}{P['oi']}+(internal_ai_reading=2)*{COL[p]}{P['shadow']}" for p in FC + ["26"]},
                                                         **{p: f"={COL[p]}{P['oi']}" for p in HIST}}, bold=True)
    pput(s, "om", "  營業利益率", "%", {p: f"={COL[p]}{P['oi']}/{COL[p]}{P['rev']}" for p in YK}, "0.0%")
    pput(s, "om_si", "  SI 營業利益率", "%", {p: f"={COL[p]}{P['oi_si']}/{COL[p]}{P['si']}" for p in YK}, "0.0%")
    pput(s, "em", "  調整後 EBITDA 率", "%", {p: f"={COL[p]}{P['ebitda']}/{COL[p]}{P['rev']}" for p in YK}, "0.0%")
    P["ii"] = r; r += 1; P["ie"] = r; r += 1
    v = {p: f"={QA('oie', p)}" for p in ("m25", "1H")}
    for p in FC: v[p] = 0
    v["26"] = f"=E{r}+F{r}"
    pput(s, "oie", "其他收益（預測期 0）", "US$B", v, note="9M26 −0.937（含債務清償損失 1.544、TBC 利益 0.561）")
    v = {p: f"={COL[p]}{P['oi']}+{QA('intExp', p)}+{QA('intInc', p)}+{COL[p]}{P['oie']}" for p in ("m25", "1H")}
    for p in FC: v[p] = f"={COL[p]}{P['oi']}+{COL[p]}{P['ii']}-{COL[p]}{P['ie']}+{COL[p]}{P['oie']}"
    v["26"] = f"=E{r}+F{r}"
    pput(s, "pt", "稅前利益", "US$B", v)
    v = {p: "=" + QA("taxa", p) for p in ("m25", "1H")}
    for p in FC: v[p] = f"={COL[p]}{P['pt']}*tax"
    v["26"] = f"=E{r}+F{r}"
    pput(s, "tx", "所得稅", "US$B", v)
    pput(s, "ni", "淨利", "US$B", {p: f"={COL[p]}{P['pt']}-{COL[p]}{P['tx']}" for p in ["m25", "1H"] + FC + ["26"]}, bold=True)
    pput(s, "chk6", "檢查：實績淨利 − Q 頁", "US$B", {p: f"={COL[p]}{P['ni']}-{QA('ni', p)}" for p in ("m25", "1H")}, "0.000")
    pput(s, "dd", "視同股利（特別股轉換）", "US$B", {"1H": "=deemed_1H", **{p: 0 for p in FC}, "26": f"=E{r}+F{r}"})
    pput(s, "nic", "歸屬普通股淨利", "US$B", {p: f"={COL[p]}{P['ni']}-{COL[p]}{P['dd']}" for p in ["1H"] + FC + ["26"]})
    P["she"] = r; r += 1; P["sh"] = r; r += 1
    pput(s, "eps", "EPS（GAAP 稀釋，美元）", "US$", {p: f"={COL[p]}{P['nic']}/{COL[p]}{P['sh']}" for p in ["1H"] + FC + ["26"]}, "0.00", bold=True)
    pput(s, "epsv", "EPS（評價口徑；讀法 2 含稅後影子效益，美元）", "US$", {p: f"=({COL[p]}{P['nic']}+(internal_ai_reading=2)*{COL[p]}{P['shadow']}*(1-tax))/{COL[p]}{P['sh']}" for p in FC + ["26"]}, "0.00")
    r += 1
widths(PL)
PL.freeze_panes = "C4"
CHKS = [("chk1", "檢查：Space 子列合計 − Space"), ("chk2", "檢查：Connectivity 子列合計 − Connectivity"), ("chk3", "檢查：SI 子列合計 − SI"),
        ("chk3b", "檢查：SI S&I 命題子列合計 − SI Solutions & Infrastructure"), ("chk4", "檢查：分部合計 − 合併營收"), ("chk5", "檢查：分部營業利益合計 − 合併營業利益")]
for i, (k, lab) in enumerate(CHKS):
    rr = SUMROW + i
    PL.cell(rr, 1, lab); PL.cell(rr, 2, "US$B")
    for p in YK:
        c = COL[p]
        if PL[f"{c}{PR_['A'][k]}"].value is None: continue
        PL[f"{c}{rr}"] = "=MAX(" + ",".join(f"ABS({c}{PR_[s][k]})" for s in "ABC") + ")"
        PL[f"{c}{rr}"].number_format = "0.000"
    PL.cell(rr, NOTE_C, "三情境各區塊同名核對列的最大絕對值；必須為 0（tools/segment_check 讀本列）")

# =====================================================================================================
# CF：營運現金 − 資本支出 → 自由現金流（兩種口徑）；融資；收支關卡
CF["A1"] = ("CF — 現金流（US$B）。營運現金＝淨利＋折舊＋股權報酬＋營運資金；資本支出＝Space＋Connectivity（Seg）＋SI 現金資本支出（Thesis）。"
            "收支關卡口徑（審查第 2 條，10-30 更正）＝營運現金 − 資本支出 − 融資租賃本金 − 以其他融資取得之 PP&E（Valor 失敗售後租回本金不扣，列融資來源）；公司口徑 FCF＝營運現金 − 資本支出（並列）")
CF["A2"] = ("2026 年 9M：IPO 淨額 85.7、IPO 前發行 8.3、發債 51.8／償還 39.8（過橋與 xAI 舊債清償）。預測期不配息、不買回；EchoStar 頻譜現金（2026Q4 0.385、FY2027 9.328）列投資活動（按成本、價值中性）；"
            "現金低於最低現金 30 時以新債補足。Valor 失敗售後租回的新增借款與本金償還（債務到期表）列在融資，與其他債務同處理（10-30 更正）")
CR = {s: {} for s in "ABC"}
r = 4
CF.cell(r, 1, "收支關卡（地圖讀這兩列；FY2026–FY2030，FY2026 含 9M 實績）").font = BOLD; r += 1
hdr(CF, r, ["項目", "情境 A", "情境 B", "情境 C", "說明"]); r += 1
GATE = r; r += 7
def cput(s, key, label, unit, vals, fmt="#,##0.000", note=None, **kw):
    global r
    put(CF, r, label, unit, vals, fmt, note, **kw); CR[s][key] = r; r += 1
for s in "ABC":
    R = SR[s]; P = PR_[s]; C = CR[s]
    CF.cell(r, 1, SCN[s][2]).font = BOLD; CF.cell(r, 1).fill = SUB; r += 1
    hdr(CF, r, MODEL_HDR); r += 1
    P3 = ["1H"] + FC + ["26"]
    cput(s, "ni", "淨利", "US$B", {p: f"=PL!{COL[p]}{P['ni']}" for p in P3})
    cput(s, "da", "折舊攤銷", "US$B", {p: f"=PL!{COL[p]}{P['da']}" for p in P3})
    cput(s, "sbc", "股權報酬（非現金；含 Cursor 收購後服務期獎酬）", "US$B", {p: f"=PL!{COL[p]}{P['sbc']}" for p in P3})
    cput(s, "wc", "營運資金變動（流入＋）", "US$B", {"2H": f"=wc_k*(PL!F{P['rev']}-({QA('rev', '25')}-{QA('rev', 'm25')}))",
         **{p: f"=wc_k*(PL!{COL[p]}{P['rev']}-PL!{COL[prevfy(p)]}{P['rev']})" for p in ANN}, "26": f"=F{r}"},
         note="Q4 26＝wc_k ×(Q4 26 營收 − 2025Q4 營收〔FY2025（424B4）− 9M25〕)；之後＝營收增量 × wc_k")
    cput(s, "oth", "其他（9M26 實績差額：營運資金、遞延稅、清償損失等；預測期 0）", "US$B",
         {"1H": f"=cfo_9m-E{C['ni']}-E{C['da']}-E{C['sbc']}", **{p: 0 for p in FC}, "26": f"=E{r}+F{r}"})
    cput(s, "cfo", "營運現金流", "US$B", {p: f"={COL[p]}{C['ni']}+{COL[p]}{C['da']}+{COL[p]}{C['sbc']}+N({COL[p]}{C['wc']})+{COL[p]}{C['oth']}" for p in P3}, bold=True)
    cput(s, "cx_sp", "資本支出：Space", "US$B", {"1H": "=" + QA("capex_space", "1H"), **{p: f"=Seg!{COL[p]}{R['cx_sp']}" for p in FC}, "26": f"=E{r}+F{r}"})
    cput(s, "cx_cn", "資本支出：Connectivity", "US$B", {"1H": "=" + QA("capex_conn", "1H"), **{p: f"=Seg!{COL[p]}{R['cx_cn']}" for p in FC}, "26": f"=E{r}+F{r}"})
    cput(s, "cx_si", "資本支出：SI（現金）", "US$B", {p: f"=Thesis!{COL[p]}{T['si_cash']}" for p in P3})
    cput(s, "cx", "資本支出合計（現金）", "US$B", {p: f"={COL[p]}{C['cx_sp']}+{COL[p]}{C['cx_cn']}+{COL[p]}{C['cx_si']}" for p in P3}, bold=True)
    cput(s, "chk", "檢查：9M26 資本支出 − 10-Q 購置不動產與設備", "US$B", {"1H": f"=E{C['cx']}-capex_9m"}, "0.000")
    if STAGE >= 4:
        cput(s, "chk_q4", "檢查：Q4 26 合併資本支出（現金）− 2026Q4 指引中值 cx_q4（G1）", "US$B", {"2H": f"=F{C['cx']}-cx_q4"}, "0.000")
    cput(s, "fin", "以其他融資取得 PP&E（非現金；SI）", "US$B", {p: f"=Thesis!{COL[p]}{T['si_fin']}" for p in P3})
    cput(s, "lease", "融資租賃本金", "US$B", {"1H": "=lease_1H", **{p: f"=lease_{p}" for p in FC}, "26": f"=E{r}+F{r}"})
    cput(s, "slb", "債務到期償還（含 Valor 失敗售後租回本金；融資活動，不扣 FCF）", "US$B", {"1H": "=slb_1H", **{p: f"=mat_{p}" for p in FC}, "26": f"=E{r}+F{r}"},
         note="10-30 更正：Valor 失敗售後租回資產原以現金購置、已在資本支出內，付款以債務入帳 → 本金償還列融資來源（與其他債務同處理），不扣 FCF。9M26 未單獨揭露（0）；預測期＝10-Q 到期表")
    cput(s, "fcf_co", "公司口徑 FCF（營運現金 − 資本支出）", "US$B", {p: f"={COL[p]}{C['cfo']}-{COL[p]}{C['cx']}" for p in P3})
    cput(s, "fcf", "自由現金流（收支關卡口徑：− 融資租賃本金 − 以其他融資取得 PP&E）", "US$B",
         {p: f"={COL[p]}{C['fcf_co']}-{COL[p]}{C['lease']}-{COL[p]}{C['fin']}" for p in P3}, bold=True, fill=SUB)
    cput(s, "spec", "EchoStar 頻譜（投資活動；按成本）", "US$B", {"1H": 0, "2H": "=spec_2h", 27: "=spec_27", **{p: 0 for p in ANN[1:]}, "26": f"=E{r}+F{r}"})
    cput(s, "dnet", "9M26 債務淨流入／預測期已知新債", "US$B", {"1H": "=debt_1H", **{p: 0 for p in FC}, "26": f"=E{r}+F{r}"})
    cput(s, "eq", "股權淨流入（9M26 IPO 等）", "US$B", {"1H": "=eq_1H", **{p: 0 for p in FC}, "26": f"=E{r}+F{r}"})
    cput(s, "copen", "期初現金（現金＋有價證券）", "US$B", {"1H": "=cash_ye25", **{p: f"={COL[prevp(p)]}{r + 4}" for p in FC}})
    C["oth2"] = r; r += 1
    cput(s, "pre", "新債前現金", "US$B", {"1H": f"=E{C['copen']}+E{C['cfo']}-E{C['cx']}-E{C['lease']}+E{C['dnet']}+E{C['eq']}+E{C['oth2']}",
         **{p: f"={COL[p]}{C['copen']}+{COL[p]}{C['cfo']}-{COL[p]}{C['cx']}-{COL[p]}{C['lease']}-{COL[p]}{C['slb']}-{COL[p]}{C['spec']}" for p in FC}})
    cput(s, "plug", "新增舉債（現金低於最低現金時）", "US$B", {"1H": 0, **{p: f"=MAX(0,min_cash-{COL[p]}{C['pre']})" for p in FC}, "26": f"=E{r}+F{r}"})
    cput(s, "cend", "期末現金（現金＋有價證券）", "US$B", {p: f"={COL[p]}{C['pre']}+{COL[p]}{C['plug']}" for p in ["1H"] + FC})
    assert C["cend"] == C["copen"] + 4
    put(CF, C["oth2"], "其他（9M26 實績差額：收購現金、產品回饋金、匯率、頻譜預付等；預測期 0）", "US$B",
        {"1H": f"=cash_0-(E{C['copen']}+E{C['cfo']}-E{C['cx']}-E{C['lease']}+E{C['dnet']}+E{C['eq']})", **{p: 0 for p in FC}})
    cput(s, "chk2", "檢查：9M26 期末現金 − 2026-09-30 資產負債表", "US$B", {"1H": f"=E{C['cend']}-cash_0"}, "0.000")
    cput(s, "dopen", "期初債務本金", "US$B", {"1H": "=debt_ye25", **{p: f"={COL[prevp(p)]}{r + 1}" for p in FC}})
    cput(s, "dend", "期末債務本金（＋以其他融資取得 PP&E）", "US$B", {"1H": "=debt_0", **{p: f"={COL[p]}{C['dopen']}-{COL[p]}{C['slb']}+{COL[p]}{C['plug']}+{COL[p]}{C['fin']}" for p in FC}})
    cput(s, "nc", "淨現金（現金 − 債務）", "US$B", {p: f"={COL[p]}{C['cend']}-{COL[p]}{C['dend']}" for p in ["1H"] + FC})
    r += 1
widths(CF)
CF.freeze_panes = "C4"
# v0.2.6（驗收 M6，B4）：融資可行性檢查——新債以「補足最低現金」機械產生；檢查每年槓桿與利息保障倍數，超過門檻只 WARN、不截斷（完整內生化不做，見不需驗收清單 X9）
r = CF.max_row + 2
CF.cell(r, 1, "融資可行性檢查（v0.2.6；門檻 In 頁 lev_max、icr_min；超過只 WARN，不截斷基準）").font = BOLD; r += 1
FINCHK = {}
for s in "ABC":
    P = PR_[s]; C = CR[s]
    put(CF, r, f"情境 {s}：淨負債 ÷ 合併調整後 EBITDA", "x", {p: f'=IF(PL!{COL[p]}{P["ebitda"]}>0,MAX(0,-{COL[p]}{C["nc"]})/PL!{COL[p]}{P["ebitda"]},"EBITDA≤0")' for p in ANN}, "0.00"); r += 1
    put(CF, r, f"情境 {s}：利息保障倍數（合併調整後 EBITDA ÷ 利息費用）", "x", {p: f'=IF(PL!{COL[p]}{P["ie"]}>0,PL!{COL[p]}{P["ebitda"]}/PL!{COL[p]}{P["ie"]},"無利息")' for p in ANN}, "0.0"); r += 1
    put(CF, r, f"情境 {s}：檢查（WARN＝槓桿高於上限或保障倍數低於下限）", "", {p: f'=IF(OR(N({COL[p]}{r - 2})>lev_max,AND(ISNUMBER({COL[p]}{r - 1}),{COL[p]}{r - 1}<icr_min)),"WARN","OK")' for p in ANN}, "@"); r += 1
    FINCHK[s] = r - 1
CF.cell(r, 1, "WARN 年數（FY2027–FY2032；A／B／C）")
for j, s in enumerate("ABC"): CF.cell(r, 3 + j, f'=COUNTIF(H{FINCHK[s]}:M{FINCHK[s]},"WARN")')
FINCHK["n"] = r
GL = ["收支關卡：自由現金流（收支關卡口徑，五年合計）", "  對照：公司口徑 FCF（營運現金 − 資本支出，五年合計）", "  其中：五年新增舉債", "  期末淨現金 FY2030",
      "是否需要舉債", "檢查：收支關卡 − 首年起五年逐欄加總（FY2026＋…＋FY2030）"]
for i, lab in enumerate(GL): CF.cell(GATE + i, 1, lab)
for j, s in enumerate("ABC"):
    c = "BCD"[j]; C = CR[s]
    CF[f"{c}{GATE}"] = f"=SUM(G{C['fcf']}:K{C['fcf']})"
    CF[f"{c}{GATE + 1}"] = f"=SUM(G{C['fcf_co']}:K{C['fcf_co']})"
    CF[f"{c}{GATE + 2}"] = f"=SUM(G{C['plug']}:K{C['plug']})"
    CF[f"{c}{GATE + 3}"] = f"=K{C['nc']}"
    for k_ in range(4): CF[f"{c}{GATE + k_}"].number_format = "#,##0.0"
    CF[f"{c}{GATE + 4}"] = f'=IF({c}{GATE + 2}>0.001,"需要舉債","不需舉債（IPO 現金足以支應）")'
    CF[f"{c}{GATE + 5}"] = f"={c}{GATE}-(G{C['fcf']}+H{C['fcf']}+I{C['fcf']}+J{C['fcf']}+K{C['fcf']})"; CF[f"{c}{GATE + 5}"].number_format = "0.000"
CF.cell(GATE, 5, "審查第 2 條口徑（10-30 更正：不扣 Valor 本金）；負值＝入不敷出（由 IPO 現金與舉債支應）")
CF.cell(GATE + 1, 5, "公司口徑（不扣融資租賃本金、以融資取得 PP&E）")
for s in "ABC":
    P = PR_[s]; C = CR[s]
    put(PL, P["ii"], "利息收入（期初現金 × r_cash）", "US$B", {**{p: f"=r_cash*CF!{COL[p]}{C['copen']}*{LEN[p]}" for p in FC}, "26": f"=F{P['ii']}"})
    put(PL, P["ie"], "利息費用（期初債務 × r_debt）", "US$B", {**{p: f"=r_debt*CF!{COL[p]}{C['dopen']}*{LEN[p]}" for p in FC}, "26": f"=F{P['ie']}"})
    v = {"1H": "=sh_out"}
    for p in FC: v[p] = f"={COL[prevp(p)]}{P['she']}*(1+dil*{LEN[p]})"
    put(PL, P["she"], "期末股數（十億股）", "十億股", v, "0.000", "9M26 期末＝10-Q 封面 A＋B 股；之後 ×(1＋dil × 期間長度)；不買回")
    v = {"1H": "=sh_dil_1H", "26": f"=0.75*E{P['sh']}+0.25*F{P['sh']}"}
    for p in FC: v[p] = f"=({COL[prevp(p)]}{P['she']}+{COL[p]}{P['she']})/2"
    put(PL, P["sh"], "平均稀釋股數（十億股）", "十億股", v, "0.000", "9M26 為 IPO 前後加權（10-Q）")

# =====================================================================================================
# Val：0.0 折現率、0.1 DCF、0.15 SI 對外出租模組 DCF、0.2 分部加總、0.3 結論
V["A1"] = ("Val — 目標價（2027-12-23）＝DCF 50%＋分部加總（SOTP）50%；情境權重 A 25%／B 50%／C 25%（In 頁，黃底＝判斷題）。分部加總即本模型的 Comparable（在分部層做）。"
           "主值＝自用 AI 讀法 2（In 頁 internal_ai_reading），讀法 1 並列")
V["A2"] = ("DCF：無槓桿自由現金流（NOPAT＋折舊 − 全部投資〔現金資本支出＋以其他融資取得 PP&E〕＋營運資金；股權報酬視為成本、不加回）以 WACC 折現到評價日 2026-09-30（期中慣例），"
           "終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)，以 ke 推到目標時點。SOTP：目標時點 NTM 分部調整後 EBITDA × 同業倍數；SI 對外出租用自身 DCF；Space 用 EV／營收")
VR_ = {}
SENS = json.load(open(A.sens, encoding="utf-8")) if A.sens else {}
r = 4
COLS3 = "BCD"
def vput(key, label, vals, fmt="#,##0.00", note=None, bold=False, fill=None):
    global r
    V.cell(r, 1, label)
    if bold: V.cell(r, 1).font = BOLD
    for j, v in enumerate(vals):
        if v is None: continue
        c = V.cell(r, 2 + j, v); c.number_format = fmt[j] if isinstance(fmt, (list, tuple)) else fmt
    if note: V.cell(r, 5, note)
    if fill:
        for cc in range(1, 6): V.cell(r, cc).fill = fill
    if key: VR_[key] = r
    r += 1
S3 = lambda f: [f(s) for s in "ABC"]
X3 = lambda s: COLS3["ABC".index(s)]
V.cell(r, 1, "0.3 結論").font = BOLD; r += 1
hdr(V, r, ["項目", "數值", "對照", "對照", "說明"]); r += 1
CONC = r; r += 27
V.cell(r, 1, "0.0 折現率（CAPM；負債含融資租賃）").font = BOLD; r += 1
hdr(V, r, ["項目", "數值", "", "", "說明"]); r += 1
vput("emkt", "股權市值 E＝評價日股價 × 流通股", ["=px_val*sh_out"], "#,##0.0")
vput("dmkt", "負債 D（債務本金＋融資租賃）", ["=debt_0+fin_lease"], "#,##0.0")
vput("ke", "股東權益成本 ke＝rf＋β × ERP", ["=rf+beta*erp"], "0.00%", note='="β（判斷）"&TEXT(beta,"0.00")')
dn("ke", f"Val!$B${VR_['ke']}")
vput("kdat", "稅後債務成本", ["=kd*(1-tax_w)"], "0.00%")
vput("wacc", "WACC（＋wacc_adj，Sens 用）", [f"=(B{VR_['emkt']}*ke+B{VR_['dmkt']}*B{VR_['kdat']})/(B{VR_['emkt']}+B{VR_['dmkt']})+wacc_adj"], "0.00%", bold=True)
dn("wacc", f"Val!$B${VR_['wacc']}")
vput("ronic", "永續期新投資報酬 RONIC＝WACC＋ronic_sp", ["=wacc+ronic_sp"], "0.00%")
dn("ronic", f"Val!$B${VR_['ronic']}")
r += 1
V.cell(r, 1, "0.1 DCF（無槓桿自由現金流；三情境各一區塊；欄 F＝Q4 26、H–M＝FY2027–FY2032）＋0.15 SI 對外出租模組 DCF（分部加總的對外出租腿）").font = BOLD; r += 1
DC = {s: {} for s in "ABC"}
VC = {"2H": "F", 27: "H", 28: "I", 29: "J", 30: "K", 31: "L", 32: "M"}
for s in "ABC":
    P = PR_[s]; C = CR[s]; D = DC[s]; R = SR[s]
    V.cell(r, 1, SCN[s][2]).font = BOLD; V.cell(r, 1).fill = SUB; r += 1
    hdr(V, r, ["項目", "", "", "", "說明", YH["2H"], "", YH[27], YH[28], YH[29], YH[30], YH[31], YH[32]]); r += 1
    def drow(key, label, f, fmt="#,##0.00", note=None):
        global r
        V.cell(r, 1, label)
        for p in FC:
            c = V[f"{VC[p]}{r}"]; c.value = f(p); c.number_format = fmt
        if note: V.cell(r, 5, note)
        D[key] = r; r += 1
    drow("ebit", "營業利益（財報口徑 EBIT）", lambda p: f"=PL!{COL[p]}{P['oi']}")
    drow("nopat", "NOPAT＝(EBIT＋sbc_add × 股權報酬) ×(1 − 稅率)", lambda p: f"=({VC[p]}{D['ebit']}+sbc_add*PL!{COL[p]}{P['sbc']})*(1-tax)")
    drow("da", "＋折舊攤銷", lambda p: f"=PL!{COL[p]}{P['da']}")
    drow("cx", "− 投資（現金資本支出＋以其他融資取得 PP&E）", lambda p: f"=CF!{COL[p]}{C['cx']}+CF!{COL[p]}{C['fin']}")
    drow("wc", "＋營運資金變動", lambda p: f"=CF!{COL[p]}{C['wc']}")
    drow("ufcf", "無槓桿自由現金流（財報口徑）", lambda p: f"={VC[p]}{D['nopat']}+{VC[p]}{D['da']}-{VC[p]}{D['cx']}+{VC[p]}{D['wc']}")
    drow("shd", "自用 AI 影子效益（稅後；讀法 2 加入）", lambda p: f"=PL!{COL[p]}{P['shadow']}*(1-tax)")
    drow("tvn", "終值用 NOPAT（終值期稅率 tax_tv）", lambda p: f"=({VC[p]}{D['ebit']}+sbc_add*PL!{COL[p]}{P['sbc']})*(1-tax_tv)")
    drow("tvf", "終值用無槓桿自由現金流（tax_tv；tv_alt＝1 時用）", lambda p: f"={VC[p]}{D['tvn']}+{VC[p]}{D['da']}-{VC[p]}{D['cx']}+{VC[p]}{D['wc']}")
    drow("shdt", "終值用影子效益（tax_tv）", lambda p: f"=PL!{COL[p]}{P['shadow']}*(1-tax_tv)")
    drow("t", "折現年數（評價日 2026-09-30 起，期中）", lambda p: "=t_q4" if p == "2H" else f"={PY[p]}+mid-t_val", "0.00")
    drow("df", "折現因子 1 ÷ (1＋WACC)^年數", lambda p: f"=1/(1+wacc)^{VC[p]}{D['t']}", "0.0000")
    drow("pv", "現值（財報口徑）", lambda p: f"={VC[p]}{D['ufcf']}*{VC[p]}{D['df']}")
    drow("pvs", "現值（影子效益）", lambda p: f"={VC[p]}{D['shd']}*{VC[p]}{D['df']}")
    drow("r_e", "0.15 SI 對外出租 EBITDA", lambda p: f"=PL!{COL[p]}{P['e_rent']}")
    drow("r_d", "0.15 對外新增 AI 折舊", lambda p: f"=Thesis!{COL[p]}{T['da_ext']}")
    drow("r_np", "0.15 對外出租 NOPAT", lambda p: f"=({VC[p]}{D['r_e']}-{VC[p]}{D['r_d']})*(1-tax)")
    drow("r_npt", "0.15 對外出租終值用 NOPAT（tax_tv）", lambda p: f"=({VC[p]}{D['r_e']}-{VC[p]}{D['r_d']})*(1-tax_tv)")
    drow("r_cx", "0.15 對外出租投資（SI 投資 × ext_sh）", lambda p: f"=Thesis!{COL[p]}{T['si_inv']}*ext_sh")
    drow("r_f", "0.15 對外出租自由現金流", lambda p: f"={VC[p]}{D['r_np']}+{VC[p]}{D['r_d']}-{VC[p]}{D['r_cx']}")
    drow("r_pv", "0.15 現值", lambda p: f"={VC[p]}{D['r_f']}*{VC[p]}{D['df']}")
    r += 1
V.cell(r, 1, "DCF 彙總").font = BOLD; r += 1
hdr(V, r, ["項目", "情境 A", "情境 B", "情境 C", "說明"]); r += 1
TV_T = lambda s: f"($M${DC[s]['t']}+mid)"
vput("pvx", "明確期現值合計（財報口徑）", S3(lambda s: f"=SUM(F{DC[s]['pv']}:M{DC[s]['pv']})"))
vput("tvv", "終值（FY2032 年底，財報口徑）", S3(lambda s: f"=IF(tv_alt=1,M{DC[s]['tvf']}*(1+g_tv)/(wacc-g_tv),M{DC[s]['tvn']}*(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv))"),
     note="價值驅動：NOPAT(FY2033，終值期稅率 21%) ×(1 − g ÷ RONIC) ÷ (WACC − g)")
vput("pvtv", "終值現值", S3(lambda s: f"={X3(s)}{VR_['tvv']}/(1+wacc)^{TV_T(s)}"))
vput("ev1", "企業價值 EV（讀法 1：自用 AI 只計成本）", S3(lambda s: f"={X3(s)}{VR_['pvx']}+{X3(s)}{VR_['pvtv']}"))
vput("pvsx", "＋自用 AI 影子效益現值：明確期", S3(lambda s: f"=SUM(F{DC[s]['pvs']}:M{DC[s]['pvs']})"))
vput("pvstv", "＋自用 AI 影子效益現值：終值", S3(lambda s: f"=IF(tv_alt=1,M{DC[s]['shdt']}*(1+g_tv)/(wacc-g_tv),M{DC[s]['shdt']}*(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv))/(1+wacc)^{TV_T(s)}"))
vput("ev2", "企業價值 EV（讀法 2：自用 AI 價值中性）", S3(lambda s: f"={X3(s)}{VR_['ev1']}+{X3(s)}{VR_['pvsx']}+{X3(s)}{VR_['pvstv']}"))
vput("ev", "企業價值 EV（主值，依 internal_ai_reading）", S3(lambda s: f"=IF(internal_ai_reading=2,{X3(s)}{VR_['ev2']},{X3(s)}{VR_['ev1']})"), bold=True)
vput("tvsh", "  其中：終值占 EV（主值）", S3(lambda s: f"=({X3(s)}{VR_['pvtv']}+(internal_ai_reading=2)*{X3(s)}{VR_['pvstv']})/{X3(s)}{VR_['ev']}"), "0.0%")
vput("nc0", "＋淨現金（評價日：現金＋有價證券 − 債務本金 − 融資租賃）", ["=cash_0-debt_0-fin_lease"] * 3)
vput("hold", "＋數位資產（比特幣帳面）＋非營業投資（長期債券、權益法投資）", ["=btc+inv_nop"] * 3)
vput("dl", "− 類債（訴訟準備）", ["=legal"] * 3, note="EchoStar 頻譜：未來付款與取得的頻譜按成本相抵（價值中性），DCF 兩邊都不計")
vput("shv", "股數（評價日 A＋B＋RSU 與選擇權庫藏股法淨股數；dil_x＝1 時改為四項全額）", ["=sh_out+dil_inc*dil_base+dil_x*(dil_perf+dil_opt+dil_rsu+dil_echo-dil_inc*dil_base)"] * 3, "0.000")
BR = lambda ev: (lambda s: "=MAX(0,({0}{1}+{0}{2}+{0}{3}-{0}{4})/{0}{5}*(1+ke)^t_tgt)".format(X3(s), VR_[ev], VR_["nc0"], VR_["hold"], VR_["dl"], VR_["shv"]))
vput("dcf1", "DCF 每股價值推到目標時點（讀法 1）", S3(BR("ev1")), note="(EV＋淨現金＋數位資產 − 類債) ÷ 股數 ×(1＋ke)^t_tgt；不配息。情境 C 權益為負，被 MAX(0) 截為 0；讀法 1 情境 B 的 EV 低於 Connectivity 分部加總 EV → DCF 隱含 SI 整體價值為負")
vput("dcf2", "DCF 每股價值推到目標時點（讀法 2）", S3(BR("ev2")))
vput("dcf12", "DCF 情境價值推到 12 個月後（主值）", S3(lambda s: f"=IF(internal_ai_reading=2,{X3(s)}{VR_['dcf2']},{X3(s)}{VR_['dcf1']})"), bold=True, fill=KEY)
vput("r_pv", "0.15 SI 對外出租明確期現值（FY2028–FY2032）", S3(lambda s: f"=SUM(I{DC[s]['r_pv']}:M{DC[s]['r_pv']})"), note="Q4 26–FY2027 已反映在 FY2027 年底淨現金")
vput("r_tv", "0.15 SI 對外出租終值現值", S3(lambda s: f"=M{DC[s]['r_npt']}*(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv)/(1+wacc)^{TV_T(s)}"))
vput("r_v", "0.15 SI 對外出租價值（FY2027 年底，與分部加總淨現金同時點）", S3(lambda s: f"=({X3(s)}{VR_['r_pv']}+{X3(s)}{VR_['r_tv']})*(1+wacc)^($H${DC[s]['t']}+mid)"), bold=True,
     note="評價日對外機隊的資本已投入（不再扣），其 EBITDA 計入；之後新增與汰換的對外投資全數扣除")
r += 1
V.cell(r, 1, "0.2 分部加總（SOTP；目標時點 NTM 分部調整後 EBITDA × 同業 EV/EBITDA；＝本模型的 Comparable）").font = BOLD; r += 1
hdr(V, r, ["同業組／倍數", "倍數", "家數", "", "說明"]); r += 1
ck = [f"pm_conn_{p_['ticker'].lower()}" for p_ in PCN["peers"]]
sk = [f"pm_si_{p_['ticker'].lower()}" for p_ in PSI["peers"]]
vput("mult_conn", f"Connectivity：衛星與電信同業 EV／NTM EBITDA 中位數（{PEER_DATE}；分離淨負債換價） × mult_cn_adj × mult_cn_pm", ["=MEDIAN(" + ",".join(ck) + ")*mult_cn_adj*mult_cn_pm", len(ck)], ["0.00", "0"], note=f"data/peers_connectivity_20261120.json（{PEER_DATE} 收盤，NTM；v0.2.10 為 20261113.json、v0.2.9 為 20261106.json）：" + "、".join(k.split("_")[-1].upper() for k in ck))
dn("mult_conn", f"Val!$B${VR_['mult_conn']}")
vput("mult_si", "讀法 1 自用 AI 營運成本扣除倍數：AI 基礎設施／雲同業中位數 × mult_si_adj", ["=MEDIAN(" + ",".join(sk) + ")*mult_si_adj", len(sk)], ["0.00", "0"],
     note=f"data/peers_si_20261120.json：CRWV、NBIS、ORCL 皆 EV／NTM EBITDA（{PEER_DATE}；分離淨負債換價，W3-7；v0.2.7 統一口徑）")
dn("mult_si", f"Val!$B${VR_['mult_si']}")
r += 1
hdr(V, r, ["分部（NTM 分部調整後 EBITDA；Space 為營收）", "情境 A", "情境 B", "情境 C", "倍數與說明", "EV：A", "EV：B", "EV：C"]); r += 1
NT = lambda s, k: f"(w_ntm27*PL!H{PR_[s][k]}+(1-w_ntm27)*PL!I{PR_[s][k]})"
NTT = lambda k: f"(w_ntm27*Thesis!H{T[k]}+(1-w_ntm27)*Thesis!I{T[k]})"
LINES = [("cn", "Connectivity（分部調整後 EBITDA）", lambda s: f"={NT(s, 'e_cn')}", "mult_conn", "衛星與電信"),
         ("so", "SI 其他：Grok／Cursor／X 與廣告（NTM 營收 × EV／營收）", lambda s: f"={NT(s, 'nr')}+{NT(s, 'ads')}", "evs_si", "EV／營收（判斷）"),
         ("sp", "Space（NTM 營收 × EV／營收）", lambda s: f"={NT(s, 'space')}", "evs_space", "EV／營收（判斷）")]
SOTP0 = r
for key, lab, f, mult, mlab in LINES:
    V.cell(r, 1, lab)
    for j, s in enumerate("ABC"):
        V.cell(r, 2 + j, f(s)).number_format = "#,##0.00"
        V.cell(r, 6 + j, f"={COLS3[j]}{r}*{mult}").number_format = "#,##0.0"
    V.cell(r, 5, f"=\"{mlab} \"&TEXT({mult},\"0.00\")&\"×\"")
    VR_["s_" + key] = r; r += 1
V.cell(r, 1, "SI 對外雲端服務（EV＝0.15 自身 DCF；EBITDA 只供參考）")
for j, s in enumerate("ABC"):
    V.cell(r, 2 + j, f"={NT(s, 'e_rent')}").number_format = "#,##0.00"
    V.cell(r, 6 + j, f"={COLS3[j]}{VR_['r_v']}").number_format = "#,##0.0"
V.cell(r, 5, "對外出租模組 DCF"); VR_["s_rent"] = r; r += 1
SOTP1 = r - 1
if STAGE >= 1:
    # v0.2 小修 (a)：SI 其他自 v0.1 二修起改 EV／NTM 營收，分部加總不再扣自用 AI 增量營運成本 → v0.1 讀法 2 的加回無對應扣除（約 +0.51／股）。
    # 改為：讀法 1（只計成本）扣自用增量營運成本 × mult_si；讀法 2（價值中性）不扣不加、只按帳面計自用新增資產。
    V.cell(r, 1, "− 自用 AI 增量營運成本（讀法 1 只計成本；讀法 2 價值中性，不扣也不加）")
    for j, s in enumerate("ABC"):
        V.cell(r, 2 + j, f"={NTT('int_opex')}").number_format = "#,##0.00"
        V.cell(r, 6 + j, f"=-{COLS3[j]}{r}*mult_si").number_format = "#,##0.0"
    V.cell(r, 5, "v0.2 小修：SI 其他以 EV／營收估值、未扣自用營運成本 → v0.1 讀法 2 的加回無對應扣除，刪除；讀法 1 改扣"); VR_["s_sh"] = r; r += 1
    vput("sev1", "分部加總 EV（讀法 1）", [f"=SUM(F{SOTP0}:F{SOTP1})+F{r - 1}", f"=SUM(G{SOTP0}:G{SOTP1})+G{r - 1}", f"=SUM(H{SOTP0}:H{SOTP1})+H{r - 1}"], "#,##0.0")
else:
    vput("sev1", "分部加總 EV（讀法 1）", [f"=SUM(F{SOTP0}:F{SOTP1})", f"=SUM(G{SOTP0}:G{SOTP1})", f"=SUM(H{SOTP0}:H{SOTP1})"], "#,##0.0")
    V.cell(r, 1, "＋自用 AI 增量營運成本加回（讀法 2；價值中性）")
    for j, s in enumerate("ABC"):
        V.cell(r, 2 + j, f"={NTT('int_opex')}").number_format = "#,##0.00"
        V.cell(r, 6 + j, f"={COLS3[j]}{r}*mult_si").number_format = "#,##0.0"
    V.cell(r, 5, "同 Alphabet 修正二（自用 AI 的資本成本不在 EBITDA，故不加影子效益）"); VR_["s_sh"] = r; r += 1
V.cell(r, 1, "＋自用 AI 新增資產帳面淨值（FY2027 年底；讀法 2 價值中性＝按帳面）")
_nbv = f"=(1-ext_sh)*(cip_0*cip_si+Thesis!F{T['si_inv']}+Thesis!H{T['si_inv']})-(Thesis!F{T['da_int']}+Thesis!H{T['da_int']})"
for j, s in enumerate("ABC"):
    V.cell(r, 6 + j, _nbv).number_format = "#,##0.0"
V.cell(r, 5, "FY2027 年底淨現金已扣 Q4 26–FY2027 自用 AI 投資與在建工程自用部分，讀法 2 下這些資產按帳面計"); VR_["s_nbv"] = r; r += 1
if STAGE >= 1:
    vput("sev2", "分部加總 EV（讀法 2）", [f"=SUM({c}{SOTP0}:{c}{SOTP1})+{c}{VR_['s_nbv']}" for c in "FGH"], "#,##0.0")
else:
    vput("sev2", "分部加總 EV（讀法 2）", [f"=B{VR_['sev1']}+F{VR_['s_sh']}+F{VR_['s_nbv']}", f"=C{VR_['sev1']}+G{VR_['s_sh']}+G{VR_['s_nbv']}", f"=D{VR_['sev1']}+H{VR_['s_sh']}+H{VR_['s_nbv']}"], "#,##0.0")
vput("sev", "分部加總 EV（主值）", S3(lambda s: f"=IF(internal_ai_reading=2,{X3(s)}{VR_['sev2']},{X3(s)}{VR_['sev1']})"), "#,##0.0", bold=True)
if STAGE >= 2:   # v0.2 小修 (b)：Q4 26–FY2027 已付融資租賃本金已自 CF 現金扣除，只扣 FY2027 年底餘額
    vput("snc", "＋淨現金（FY2027 年底，CF 頁；減 FY2027 年底融資租賃餘額）", S3(lambda s: f"=CF!H{CR[s]['nc']}-(fin_lease-lease_2H-lease_27)"),
         note="v0.2 小修：v0.1 扣全額 fin_lease，與 CF 已付本金重複（約 0.37）")
else:
    vput("snc", "＋淨現金（FY2027 年底，CF 頁；減融資租賃）", S3(lambda s: f"=CF!H{CR[s]['nc']}-fin_lease"))
vput("shold", "＋數位資產＋非營業投資＋EchoStar 頻譜（按 Q4 26–FY2027 已付成本）", ["=btc+inv_nop+spec_2h+spec_27"] * 3, note="頻譜付款已自淨現金扣除，資產按成本加回（價值中性）")
vput("sdl", "− 類債", ["=legal"] * 3)
vput("ssh", "股數（FY2027 年底＋RSU 與選擇權庫藏股法淨股數〔含收購授予部分〕；dil_x＝1 時改為四項全額）", S3(lambda s: f"=PL!H{PR_[s]['she']}+dil_inc*(dil_base+dil_cur_net)+dil_x*(dil_perf+dil_opt+dil_rsu+dil_echo-dil_inc*(dil_base+dil_cur_net))"), "0.000")
SB2 = lambda ev: (lambda s: "=MAX(0,({0}{1}+{0}{2}+{0}{3}-{0}{4})/{0}{5})".format(X3(s), VR_[ev], VR_["snc"], VR_["shold"], VR_["sdl"], VR_["ssh"]))
vput("sotp1", "分部加總每股價值（讀法 1）", S3(SB2("sev1")))
vput("sotp2", "分部加總每股價值（讀法 2）", S3(SB2("sev2")))
vput("sotp", "分部加總每股價值（主值；目標時點）", S3(lambda s: f"=IF(internal_ai_reading=2,{X3(s)}{VR_['sotp2']},{X3(s)}{VR_['sotp1']})"), bold=True, fill=KEY)
vput("sebt", "  分部 NTM 調整後 EBITDA 合計（對照）", S3(lambda s: f"={NT(s, 'ebitda')}"), "#,##0.0")
vput("simp", "  隱含 EV ÷ NTM 調整後 EBITDA（主值）", S3(lambda s: "={0}{1}/{0}{2}".format(X3(s), VR_["sev"], VR_["sebt"])), "0.00")
vput("mkt_imp", "  對照：現價隱含 EV ÷ NTM 調整後 EBITDA（情境 B）", [f"=(px*sh_out-cash_0+debt_0+fin_lease)/C{r - 1 - 0}"], "0.00")
V[f"B{VR_['mkt_imp']}"] = f"=(px*sh_out-cash_0+debt_0+fin_lease)/C{VR_['sebt']}"
r_end = r; r = CONC
W3 = lambda row: f"tp_wA*B{row}+tp_wB*C{row}+tp_wC*D{row}"
vput("tpdcf", "DCF 目標價（情境加權）", [f"={W3(VR_['dcf12'])}"], "#,##0.00", fill=KEY)
vput("tpcomp", "Comparable 目標價（市場主流同業法）", [f"={W3(VR_['sotp'])}"], "#,##0.00", note="＝分部加總（SOTP）情境加權；Connectivity、SI 其他用同業倍數，SI 對外出租用自身 DCF，Space 用 EV／營收")
vput("tp", "目標價（DCF 與 Comparable 加權）", ["=w_dcf*B{0}+(1-w_dcf)*B{1}".format(r - 2, r - 1)], "#,##0.00", bold=True, fill=KEY,
     note='="DCF 權重 "&TEXT(w_dcf,"0%")&"、分部加總 "&TEXT(1-w_dcf,"0%")&"；自用 AI 讀法 "&internal_ai_reading')
vput("px", "現價（2026-11-20 收盤）", ["=px"], "#,##0.00", note="工作單 px1120；Yahoo Finance 日線（In 頁 px）；v0.2.10 為 11-13 收盤 139.11、v0.2.9 為 11-05 收盤 123.62、v0.2.4 為 10-29 收盤 143.89")
vput("cons", "市場共識目標價", ["=cons_tp"], "#,##0.00", note="MarketBeat 46 位分析師平均（含 10-21～10-26 財報後調整）；只作對照")
vput("up", "上檔空間：加權目標價", [f"=B{VR_['tp']}/px-1"], "0.0%", bold=True, fill=KEY)
vput("upc", "上檔空間：Comparable 目標價", [f"=B{VR_['tpcomp']}/px-1"], "0.0%")
# v0.2.6（驗收 M9，A3）：期間並列——模型折現期間由評價日起算，讀者的持有期間由現價日起算（顯示用，不被引用）
vput("days_disc", "模型折現期間（評價日 2026-09-30 → 目標日 2027-12-23；t_tgt 的天數）", ["=DATE(2027,12,23)-DATE(2026,9,30)"], "0",
     note="天；t_tgt＝本列 ÷ 365。顯示用")
vput("days_hold", "持有期間（現價日 2026-11-20 → 目標日 2027-12-23）", ["=DATE(2027,12,23)-DATE(2026,11,20)"], "0",
     note="天；上檔空間是這段期間（12 個月左右）的報酬，不是年化。顯示用")
def tier(u): return f'IF({u}>=0.5,"大於 50%",IF({u}>=0.25,"25%–50%",IF({u}>=0,"0%–25%",IF({u}>-0.25,"0%～−25%",IF({u}>-0.5,"−25%～−50%","小於 −50%")))))'
def recf(u): return f'IF({u}>=0.5,"強力買進",IF({u}>=0.25,"買進",IF({u}>-0.25,"中立",IF({u}>-0.5,"放空","強力放空"))))'
U = f"B{VR_['up']}"
vput("tier", "上檔空間級距", ["=" + tier(U)], "@", note="以「上檔空間：加權目標價」分六級（Andy 2026-10-25 14:00）")
vput("rec", "投資建議", ["=" + recf(U)], "@", bold=True, fill=KEY, note="五級固定規則：≥ +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、≤ −50% 強力放空")
# v0.2.6（驗收 §8，A4）：投資建議的條件式寫法（README、HTML 用；顯示用）
vput("rec_cond", "投資建議（條件式）", [f'="在 k 依情境路徑收斂（FY2030 情境 B k＝"&TEXT(k30_B,"0.00")&"）且自用 AI 採讀法 2（假設自用打平資金成本）的基準假設下："&B{VR_['rec']}'], "@",
     note="主要失效條件見 README 頁；支持現價所需的 k 見 Recon 第 6 節")
vput("band", "價格帶（DCF 不如預期～順利）", [f"=D{VR_['dcf12']}", f"=B{VR_['dcf12']}"], "#,##0.00", note="B＝C 情境 DCF、C＝A 情境 DCF（皆推到 12 個月後）")
vput("pess", "悲觀情境價（C 情境 DCF）", [f"=D{VR_['dcf12']}"], "#,##0.00", note="地圖「悲觀情境空間」＝本列 ÷ 現價 − 1")
vput("scen", "情境目標價（A／B／C；DCF 與分部加總加權）", S3(lambda s: "=w_dcf*{0}{1}+(1-w_dcf)*{0}{2}".format(X3(s), VR_["dcf12"], VR_["sotp"])), "#,##0.00")
vput("scenup", "情境上檔空間（A／B／C）", S3(lambda s: "={0}{1}/px-1".format(X3(s), VR_["scen"])), "0.0%")
vput("tvsh2", "DCF 終值占 EV（A／B／C）", S3(lambda s: "={0}{1}".format(X3(s), VR_["tvsh"])), "0.0%")
TPR = lambda d, sp: f"=w_dcf*({W3(VR_[d])})+(1-w_dcf)*({W3(VR_[sp])})"
vput("tp_r2", "讀法 2（自用 AI 價值中性）：目標價／上檔空間／投資建議", [TPR("dcf2", "sotp2"), f"=B{r}/px-1", "=" + recf(f"C{r}")], ["#,##0.00", "0.0%", "@"], note="活公式（主值）")
vput("tp_r1", "讀法 1（自用 AI 只計成本）：目標價／上檔空間／投資建議", [TPR("dcf1", "sotp1"), f"=B{r}/px-1", "=" + recf(f"C{r}")], ["#,##0.00", "0.0%", "@"], note="活公式（下緣敏感度）")
vput("tp_dcf12", "讀法 1／2 的 DCF 目標價（情境加權）", [f"={W3(VR_['dcf1'])}", f"={W3(VR_['dcf2'])}"], "#,##0.00")
vput("tp_sotp12", "讀法 1／2 的分部加總目標價（情境加權）", [f"={W3(VR_['sotp1'])}", f"={W3(VR_['sotp2'])}"], "#,##0.00")
vput("s2", "S2 核心問題：FY2028 SI 每 GW 年營收 ÷ Tokenomics 每 GW 年持有成本（A／B／C）", S3(lambda s: f"=Seg!I{SR[s]['s2']}"), "0.00",
     note='="假設路徑內插、非模型產出；已簽合約起始 k0＝"&TEXT(k0,"0.00")&"；FY2028 情境 B 每 GW 年營收 "&TEXT(Seg!I' + str(SR["B"]["rev_gw"]) + ',"0.0")&"、持有成本 "&TEXT(Thesis!I' + str(T["he_fl"]) + ',"0.0")&"（US$B/GW-年）"')
vput("gate", "收支關卡：FY2026–FY2030 自由現金流（收支關卡口徑；A／B／C）", S3(lambda s: f"=CF!{X3(s)}{GATE}"), "#,##0.0", note="CF 頁；公司口徑對照見 CF 頁")
vput("meth", "目標價方法", ["DCF（無槓桿 FCF、WACC、RONIC＝WACC）50%＋分部加總（Connectivity、SI 其他同業倍數；SI 對外出租自身 DCF；Space EV／營收）50%；情境 25／50／25；自用 AI 讀法 2"], "@")
vput("wsum", "檢查：情境權重合計（應為 1）", ["=ROUND(tp_wA+tp_wB+tp_wC,6)"], "0.000")
vput("chk_rd", "檢查：主值目標價 − 所選讀法的目標價（應為 0）", [f"=B{VR_['tp']}-IF(internal_ai_reading=2,B{VR_['tp_r2']},B{VR_['tp_r1']})"], "0.000")
assert r <= CONC + 27, r
r = r_end
V.column_dimensions["A"].width = 66
for c in "BCD": V.column_dimensions[c].width = 13
V.column_dimensions["E"].width = 60
for c in "FGHIJKLM": V.column_dimensions[c].width = 12

# =====================================================================================================
# Recon：口徑對照
RC["A1"] = ("Recon — 口徑對照：合併層對市場共識（Q3 後年度共識未找到，只有 2026-06-22 過期的 Simply Wall St）、逐分部對公司指引與營運數字、S2 核心問題比值的兩種讀法、"
            "每 GW 投資對照。只作對照，不作校準")
r = 3
RC.cell(r, 1, "1. 合併層：本模型 vs 過期共識（Simply Wall St，2026-06-22，IPO 後首週）").font = BOLD; r += 1
hdr(RC, r, ["項目", "年度", "情境 A", "情境 B", "情境 C", "過期共識", "B ÷ 共識 − 1", "說明"]); r += 1
RCR = {}
for k, lab, src in (("revenue", "營收", "rev"), ("earnings", "淨利", "ni"), ("fcf", "公司口徑 FCF", "fcf_co")):
    for y in (26, 27, 28):
        RC.cell(r, 1, lab); RC.cell(r, 2, f"FY20{y}")
        for j, s in enumerate("ABC"):
            col = COL["26" if y == 26 else y]
            ref = f"PL!{col}{PR_[s][src]}" if src in ("rev", "ni") else f"CF!{col}{CR[s][src]}"
            RC.cell(r, 3 + j, f"={ref}").number_format = "#,##0.00"
        RC.cell(r, 6, f"=c_{k}_{y}").number_format = "#,##0.00"
        RC.cell(r, 7, f"=D{r}/F{r}-1").number_format = "0.0%"
        if y == 26 and k == "revenue": RC.cell(r, 8, "過期：Q3 實績 14.575 遠高於當時預期（Q3 共識 12.59，Shacknews）；Q3 後年度共識未找到")
        RCR[f"{k}{y}"] = r; r += 1
RC.cell(r, 1, "市場共識目標價（MarketBeat，46 位）"); RC.cell(r, 3, "=cons_tp").number_format = "#,##0.00"
RC.cell(r, 4, f"=Val!B{VR_['tp']}").number_format = "#,##0.00"; RC.cell(r, 5, f"=D{r}/C{r}-1").number_format = "0.0%"
RC.cell(r, 8, "C＝共識、D＝本模型加權目標價、E＝差距；共識區間 75–800"); RCR["tp"] = r; r += 2
RC.cell(r, 1, "2. 逐分部：本模型（情境 B）vs 公司指引與營運數字").font = BOLD; r += 1
hdr(RC, r, ["分部／項目", "FY2026E", "FY2027E", "FY2028E", "共識", "公司指引或原文", "說明"]); r += 1
PB = PR_["B"]
for key, lab, note in (("space", "Space", "無指引"), ("conn", "Connectivity", "無指引"), ("si", "SI (Super Intelligence; formerly AI)", "無指引"),
                       ("rent", "  SI 對外雲端服務（命題子列）", "未單獨揭露；Customer B 2026Q3 5.028（衍生）"), ("nr", "  Grok／Cursor／X 訂閱、資料授權與 API（命題子列）", "未單獨揭露"),
                       ("ads", "  Advertising", "")):
    RC.cell(r, 1, lab)
    for j, p in enumerate(("26", 27, 28)): RC.cell(r, 2 + j, f"=PL!{COL[p]}{PB[key]}").number_format = "#,##0.00"
    RC.cell(r, 5, "未找到"); RC.cell(r, 6, note)
    RC.cell(r, 7, "分部共識需付費資料（未找到）" if key == "space" else ""); r += 1
RC.cell(r, 1, "SI 名目算力 2026 年底（GW）：本模型（＝G1 指引中值 gw_ye26）vs 公司 Q2 法說「逾 2 GW」、Q3 法說 10 月底「近 2 GW」"); RC.cell(r, 2, f"=Thesis!F{T['end']}").number_format = "0.00"
RC.cell(r, 6, '=TEXT(gw_ye26_co,"0.0")&"（Q2 法說）／"&TEXT(g_gw_oct,"0.0")&"（10 月底）"'); RC.cell(r, 7, "v0.2：年底值改用 Q3 法說 2.5–3 GW 中值（G1）；Q2 法說原文取代 v0.1 二手轉述"); RCR["gw26"] = r; r += 1
RC.cell(r, 1, "Backlog 62.959（67% 一年內）vs 本模型 FY2027 營收（B）"); RC.cell(r, 2, "=backlog*0.67").number_format = "#,##0.0"
RC.cell(r, 3, f"=PL!H{PB['rev']}").number_format = "#,##0.0"; RC.cell(r, 7, "Backlog 未分分部；B 欄＝一年內可認列約數"); r += 1
RC.cell(r, 1, "2026Q2 新簽雲端合約 14.1（三年固定月費）年化 vs 本模型 FY2027 對外雲端服務（B）"); RC.cell(r, 2, "=cloud_q2/3").number_format = "#,##0.0"
RC.cell(r, 3, f"=PL!H{PB['rent']}").number_format = "#,##0.0"; RC.cell(r, 7, "合約年化只是新簽部分；Q3 另有新簽、未給金額"); r += 1
RC.cell(r, 1, "不可取消承諾 FY2027（含 SI 基礎設施、第三方雲、頻譜）vs 本模型 FY2027 SI 投資（B）"); RC.cell(r, 2, "=commit_27").number_format = "#,##0.0"
RC.cell(r, 3, f"=Thesis!H{T['si_inv']}").number_format = "#,##0.0"; RC.cell(r, 7, "承諾未拆分；第三方雲容量不在名目算力內（S6）→ 可能低估 SI 算力成本"); r += 1
RC.cell(r, 1, "Cursor 收購對價（GAAP，2026-08-14）vs 本模型 SI 其他 EV（情境 B；EV／NTM 營收法）"); RC.cell(r, 2, fb("cursor.consideration")).number_format = "#,##0.0"
RC.cell(r, 3, f"=Val!G{VR_['s_so']}").number_format = "#,##0.0"; RC.cell(r, 7, "Cursor 對價 271M 股 × 141.29＋替代獎酬 4.181（事實總帳 cursor.consideration）；SI 其他另含 Grok、X 訂閱與廣告"); r += 2
RC.cell(r, 1, "3. S2 核心問題比值的讀法（審查第 3、4 條；S6）").font = BOLD; r += 1
hdr(RC, r, ["項目", "情境 A", "情境 B", "情境 C", "說明"]); r += 1
RC.cell(r, 1, "FY2028 對外每 GW 年營收（IT 口徑 GW）")
for j, s in enumerate("ABC"): RC.cell(r, 2 + j, f"=Seg!I{SR[s]['rev_gw']}").number_format = "0.00"
r += 1
RC.cell(r, 1, "FY2028 在役機隊每 GW 年持有成本（Tokenomics IF_HoldEcon；IT 口徑）")
for j, s in enumerate("ABC"): RC.cell(r, 2 + j, f"=Thesis!I{T['he_fl']}").number_format = "0.00"
r += 1
RC.cell(r, 1, "比值（讀法 A：名目算力＝IT 負載，主值）")
for j, s in enumerate("ABC"): RC.cell(r, 2 + j, f"=B{r - 2}/B{r - 1}".replace("B", "BCD"[j])).number_format = "0.00"
RC.cell(r, 5, "與 Tokenomics Interface 第 1 列 IT 關鍵電力同口徑，不乘 PUE（審查第 3 條）"); RCR["s2a"] = r; r += 1
RC.cell(r, 1, "比值（讀法 B：若名目算力實為設施功率，IT ＝ GW ÷ IF_FacilityGW 1.2）")
for j, s in enumerate("ABC"): RC.cell(r, 2 + j, f"={'BCD'[j]}{r - 1}*{tk('IF_FacilityGW', 'GB300')}").number_format = "0.00"
RC.cell(r, 5, "10-Q 定義明確排除冷卻與設施負載 → 讀法 B 不採，只列對照（S6）"); r += 1
RC.cell(r, 1, "2026Q3 實績 k（Q3 年化 SI S&I ÷ 平均在役 GW ÷ 評價日機隊持有成本；v0.3 起只作對照）"); RC.cell(r, 2, "=rev_gw0/he0").number_format = "0.00"
RC.cell(r, 5, "含 Grok／Cursor／X 收入的 GW 平均；對外出租與 GW 同比例時與對外每 GW 相同"); r += 2
RC.cell(r, 1, "4. 每 GW 投資對照").font = BOLD; r += 1
RC.cell(r, 1, "Tokenomics 每 GW 投資（GB300 錨 IT＋自建 × 機房）"); RC.cell(r, 2, "=cxgw26").number_format = "0.00"; r += 1
RC.cell(r, 1, "PP&E（伺服器與網通＋資料中心基礎設施）÷ 名目算力（2026-09-30）"); RC.cell(r, 2, "=ppe_gw").number_format = "0.00"
RC.cell(r, 5, "低於 Tokenomics：含 Hopper 舊機隊、機房部分租用；第三方雲與失敗售後租回資產另列"); r += 1
RC.cell(r, 1, "近四季 SI 投資（2025Q4–2026Q3；FY2025〔424B4〕− 9M25＋9M26＋以融資取得）÷ 名目算力增量（0.6 → 1.7）")
RC.cell(r, 2, f"=({QA('capex_si', '25')}-{QA('capex_si', 'm25')}+{QA('capex_si', '1H')}+ppefin_9m)/(gw_0-Q!C{QR['gw']})").number_format = "0.00"
RC.cell(r, 5, "含在建工程（尚未在役）→ 高於每 GW 投資屬合理"); r += 1
RC.cell(r, 1, "Q4 26 SI 投資 ÷ Q4 新增 GW（G1：指引資本支出 ÷ 指引 GW 增量）"); RC.cell(r, 2, f"=Thesis!F{T['inv_gw']}").number_format = "0.00"
RC.cell(r, 5, "低於 Tokenomics 每 GW 投資：Q4 上線的容量部分來自 9-30 在建工程 23.7（已付、照時程折舊、不另增 GW，判斷題 10）"); r += 2
# ---- 5. 法說指引校準檢查（G2）與對照（G3、G6、G7）
RC.cell(r, 1, "5. 法說指引校準檢查（G2：只作檢查、不調參）與對照（G3、G6、G7；2026Q3 法說逐字稿，Andy 提供、未入庫）").font = BOLD; R5 = r; r += 1
hdr(RC, r, ["項目", "情境 A", "情境 B", "情境 C", "說明"]); r += 1
def rc3(key, label, f, fmt="#,##0.00", note=""):
    global r
    RC.cell(r, 1, label)
    for j, s in enumerate("ABC"):
        v = f(s)
        if v is not None: RC.cell(r, 2 + j, v).number_format = fmt
    if note: RC.cell(r, 5, note)
    RCR[key] = r; r += 1
IP = lambda s, k, c: f"PL!{c}{PR_[s][k]}"
interp = lambda s, k: f"{IP(s, k, 'F')}*({IP(s, k, 'H')}/4/{IP(s, k, 'F')})^(1/2.5)"
rc3("g_arr", "12 月 ARR 指引（＝12 月單月營收 × 12）", lambda s: "=g_arr", "#,##0.0", "第 8 頁：「" + F["guide.arr.dec2026"]["quote"] + "」；Q2 法說同（第 7 頁）")
rc3("q4_hi", "  換算 2026Q4 營收：上緣（10–12 月皆在 12 月水準＝ARR ÷ 12 × 3）", lambda s: "=g_arr/12*3", "#,##0.0")
rc3("q4_mid", "  換算 2026Q4 營收：中值（月營收由 Q3 月均〔8 月中〕線性升到 12 月：Q4＝3m＋2.25 ×(12 月 − m)，m＝Q3 營收 ÷ 3）", lambda s: f"=3*(Q!F{QR['rev']}/3)+2.25*(g_arr/12-Q!F{QR['rev']}/3)", "#,##0.0",
    "換算為推論（Derived）：公司只給 12 月單月；Q4 合理區間約中值～上緣")
rc3("q4_m", "本模型 2026Q4 合併營收", lambda s: f"={IP(s, 'rev', 'F')}", "#,##0.0")
rc3("q4_gap", "  本模型 ÷ 換算中值 − 1", lambda s: f"={'BCD'['ABC'.index(s)]}{r - 1}/{'BCD'['ABC'.index(s)]}{r - 2}-1", "0.0%")
rc3("q1_g", "2027Q1 合併營收指引（中值；區間見說明）", lambda s: "=g_rq1", "#,##0.0", f'="區間 "&TEXT(In!D{IN_ROW["g_rq1"]},"0")&"–"&TEXT(In!F{IN_ROW["g_rq1"]},"0")&"（第 8 頁：「{F["guide.rev.2027q1.lo"]["quote"]}」）"')
rc3("q1_m", "本模型 2027Q1 合併營收（Q4 26 與 FY2027 季均的幾何內插：Q1＝Q4 ×(FY2027 ÷ 4 ÷ Q4)^(1/2.5)）", lambda s: "=" + interp(s, "rev"), "#,##0.0",
    "內插（Derived）：Q4 26 中點到 FY2027 中點 2.5 季、到 Q1 27 中點 1 季")
rc3("q1_in", "  是否落在指引區間", lambda s: (lambda c: f'=IF({c}{r - 1}<In!D{IN_ROW["g_rq1"]},"低於下緣",IF({c}{r - 1}>In!F{IN_ROW["g_rq1"]},"高於上緣","區間內"))')("BCD"["ABC".index(s)]), "@")
rc3("q1_gap", "  差額：落入區間須補的營收（低於下緣＝下緣 − 模型；高於上緣為負）", lambda s: (lambda c: f'=IF({c}{r - 2}<In!D{IN_ROW["g_rq1"]},In!D{IN_ROW["g_rq1"]}-{c}{r - 2},IF({c}{r - 2}>In!F{IN_ROW["g_rq1"]},In!F{IN_ROW["g_rq1"]}-{c}{r - 2},0))')("BCD"["ABC".index(s)]), "#,##0.0")
rc3("q1_gapm", "  差額：到指引中值", lambda s: (lambda c: f"=g_rq1-{c}{r - 3}")("BCD"["ABC".index(s)]), "#,##0.0")
rc3("q1_rent", "  本模型 2027Q1 SI 對外出租營收（同法內插）", lambda s: "=" + interp(s, "rent"), "#,##0.0")
rc3("q1_nr", "  本模型 2027Q1 SI 其他收入（Grok／Cursor／X；同法內插）", lambda s: "=" + interp(s, "nr"), "#,##0.0")
rc3("q1_k", "  本模型 2027Q1 k（Q4 26 k0 與 FY2027 k 線性內插 0.4）", lambda s: f"=Seg!F{SR[s]['k']}+(Seg!H{SR[s]['k']}-Seg!F{SR[s]['k']})*0.4", "0.00")
rc3("q1_gw", "  本模型 2027Q1 平均在役名目算力（2026 年底＋FY2027 新增 × 0.125）", lambda s: f"=Thesis!F{T['end']}+Thesis!H{T['adds']}*0.125", "0.00")
c_ = lambda s: "BCD"["ABC".index(s)]
rc3("x_lo", "須為真（只動一個因子）：對外出租營收倍數 x＝(Q1 對外出租＋差額) ÷ Q1 對外出租（到下緣）", lambda s: f"=({c_(s)}{RCR['q1_rent']}+{c_(s)}{RCR['q1_gap']})/{c_(s)}{RCR['q1_rent']}", "0.00",
    "對外出租＝在役 GW × ext_sh × k × 持有成本，k 與 GW 任一乘 x 即補足（其他不動）")
rc3("k_lo", "  → k 須為（Q1 k × x）", lambda s: f"={c_(s)}{RCR['q1_k']}*{c_(s)}{RCR['x_lo']}", "0.00")
rc3("gw_lo", "  → 或 2027Q1 平均在役 GW 須為（× x）", lambda s: f"={c_(s)}{RCR['q1_gw']}*{c_(s)}{RCR['x_lo']}", "0.00")
rc3("nr_lo", "  → 或 2027Q1 SI 其他收入須為（＋差額）", lambda s: f"={c_(s)}{RCR['q1_nr']}+{c_(s)}{RCR['q1_gap']}", "#,##0.0")
rc3("x_mid", "  （到指引中值的倍數 x；k、GW 同乘）", lambda s: f"=({c_(s)}{RCR['q1_rent']}+{c_(s)}{RCR['q1_gapm']})/{c_(s)}{RCR['q1_rent']}", "0.00")
r += 1
rc3("gw27", "G3：FY2027 年底名目算力：本模型 vs Musk「13 GW」（說明欄：20 GW 以上機率上升）", lambda s: f"=Thesis!H{T['end']}", "0.00",
    f'="管理層 "&TEXT(gw27_mgmt,"0")&" GW（高度有信心）；"&TEXT(g_gw27x,"0")&" GW 以上「機率上升」。管理層路徑案見 Sens（mgmt_gw27）"')
rc3("ppw", "定價對照：法說每瓦 50 美元（讀為每年）vs 2026Q3 實績每 GW 年營收 vs 已簽合約每 GW 年營收（US$B/GW-年）", lambda s: "=g_ppw" if s == "A" else ("=rev_gw0" if s == "B" else "=ct_rev_gw"), "0.00",
    "A 欄＝法說「略高於每瓦 30–50 美元上緣」；v0.3 更正：前版推定為三年合約總價而除以 3，但 Google 合約月費 0.92 × 12 ÷ 11 萬顆 GPU ≈ 每顆每年 10 萬美元，與每瓦每年約 50 美元一致，改讀為每年；B 欄＝2026Q3 實績；C 欄＝已簽合約（分母含尚未計費的算力，故低於單約定價）")
rc3("bl", "G7：Backlog（法說 63、其中遞延收入 17.5）vs 10-Q 62.959", lambda s: "=g_backlog" if s == "A" else ("=g_backlog_dr" if s == "B" else "=backlog"), "#,##0.0",
    "A＝法說總額、B＝已列遞延收入、C＝10-Q；未分分部")
rc3("bl1", "G7：Backlog 一年內約 42 vs 本模型 2026-10～2027-09 SI 對外出租營收（Q4 26＋0.75 × FY2027）", lambda s: f"=PL!F{PR_[s]['rent']}+0.75*PL!H{PR_[s]['rent']}", "#,##0.0",
    f'="法說一年內 "&TEXT(g_backlog_1y,"0")&"（含 Space、Connectivity 合約，未分分部；雲端合約可 90 天通知終止）。只作對照、不進基準"')
rc3("bl1t", "  同期本模型合併營收（Q4 26＋0.75 × FY2027）", lambda s: f"=PL!F{PR_[s]['rev']}+0.75*PL!H{PR_[s]['rev']}", "#,##0.0")
rc3("cur", "G6：Cursor 留任與替換獎酬：法說約 23（約三年）vs 10-Q 收購後服務期 23.376（加權 2.8 年）", lambda s: "=g_cur_ret" if s == "A" else (f"={fb('cursor.postSvcAwards')}" if s == "B" else "=sbc_cur_left"), "#,##0.00",
    "A＝法說、B＝10-Q 總值、C＝模型尚未認列 22.159（2.65 年）。口徑不同：法說含替換獎酬（10-Q 列收購對價 4.181），以 10-Q 為準（G6）")
rc3("cur2", "G6：Cursor 股權價值：法說 60 vs 10-Q GAAP 對價 42.474＋收購後服務期 23.376", lambda s: "=g_cur_eq" if s == "A" else (f"={fb('cursor.consideration')}+{fb('cursor.postSvcAwards')}" if s == "B" else None), "#,##0.0",
    "法說口徑（簽約時股價？）與 GAAP（交割日 141.29）不同，只作對照")
# v0.2.6：6. k 分解、支持現價所需的 k、自用 AI 可歸因現金流（驗收 A6、B1、B2；只作對照、不進基準）
KRQ_F = os.path.join(HERE, "data", f"kreq_{VER.replace('.', '').lstrip('v')}.json")
KRQ = json.load(open(KRQ_F, encoding="utf-8")) if os.path.exists(KRQ_F) else None
SV = lambda k: (SENS.get(k) or {}).get("tp")
r += 1
RC.cell(r, 1, "6. k 分解、支持現價所需的 k 與自用 AI 可歸因現金流（v0.2.6；只作對照、不進基準；B／C／D 欄意義見各列說明）").font = BOLD; R6 = r; r += 1
hdr(RC, r, ["項目", "B", "C", "D", "說明（標記；來源）"]); r += 1
def rc6(key, label, vals, fmt="0.00", note=""):
    global r
    RC.cell(r, 1, label)
    for j, v in enumerate(vals):
        if v is not None: RC.cell(r, 2 + j, v).number_format = fmt
    RC.cell(r, 5, note); RCR[key] = r; r += 1
RC.cell(r, 1, "6a. 支持現價所需的 k（what must be true；整本重算反解，spacex/kreq_v02.py）").font = BOLD; r += 1
if KRQ and KRQ["flat"]["solved"]:
    rc6("kreq_flat", "k 不收斂：三情境 k 由 Q4 26 起維持同一值，加權目標價＝現價所需的 k（B）", [KRQ["flat"]["k"]], "0.00",
        f"Derived；{os.path.basename(KRQ_F)}（該點加權目標價 {KRQ['flat']['tp']:.2f}）。這是目標價＝現價的點，不是評等門檻：k 若一直維持已簽合約水準，目標價升到 Sens「k 不收斂」案。結論承重的是「收斂」本身")
else:
    rc6("kreq_flat", "k 不收斂：支持現價所需的 k（B）", ["未解（kreq 檔不存在）"], "@", "Derived")
if KRQ and KRQ["conv"]["solved"]:
    rc6("kreq_conv", "k 依基準收斂（FY2030 情境值不變）：加權目標價＝現價所需的 Q4 26 起始 k0（B）", [KRQ["conv"]["k"]], "0.00", f"Derived；{os.path.basename(KRQ_F)}")
elif KRQ:
    rc6("kreq_conv", "k 依基準收斂（FY2030 情境值不變）：搜尋上限 k0（B）與該點加權目標價（C）", [KRQ["conv"]["k_cap"], KRQ["conv"]["tp_at_cap"]], "0.00",
        "Derived；收斂路徑下即使起始 k0 達上限，加權目標價仍低於現價——只要 k 向 FY2030 情境值收斂，起點多高都不足以支持現價")
rc6("k_obs", "對照：基準起始 k0＝已簽合約（B）、2026Q3 實績 k（C）、2027Q1 營收指引反解 k0（D）", ["=k0", "=rev_gw0/he0", G2CAL["k0"] if G2CAL else None], "0.00",
    "B Derived（合約月費，Interested-party）；C Derived（10-Q）；D Derived from Interested-party（公司指引，g2cal_v021_20261030.json）")
RC.cell(r, 1, "6b. k 的分項（k＝每 GW 年營收 ÷ Tokenomics 每 GW 年持有成本；每 GW 年營收＝實收價 × 可售量 × 利用率）——可觀察到哪裡").font = BOLD; r += 1
rc6("kd_ppw", "公司定價陳述：每瓦每年 50 美元（B）vs 2026Q3 實績每 GW 年營收（C）vs 已簽合約（D）（US$B/GW-年）", ["=g_ppw", "=rev_gw0", "=ct_rev_gw"], "0.00",
    "B Interested-party（法說口頭，口徑未說明）；C Derived。同 Recon 第 5 節定價對照")
rc6("kd_tk_spot", "Tokenomics v21.8 並列：SpaceX CFO 現貨價約當持有成本倍數（B 低、C 高）", [4.6, 5.2], "0.0",
    "Derived from Interested-party（CFO 法說；短約、可 90 天終止、短缺期）；Tokenomics docs/workorders/20261102_v21.8_財報季與月度證據.md。只作參照")
rc6("kd_tk_real", "Tokenomics v21.8 並列：已實現粗估倍數（B 低、C 高）", [1.4, 2.8], "0.0", "Derived；同上。2026Q3 實績 k 1.87 落在此區間內；已簽合約起始 k0 略高於上緣")
rc6("kd_tk_new", "Tokenomics 計價倍數 AL_SpendBasis：2026 新約區間（B 低、C 高）", [1.36, 2.30], "0.00", "Derived；Tokenomics v21.10。出租方新約相對持有成本的倍數，作長約鎖價的外部參照")
for lab in ("每 GPU-hour 實收價", "可售利用率（對外出租在役 GW 中實際計費的比例）", "合約期限結構與終止權（法說：雲端合約可 90 天通知終止）", "客戶集中度（Customer B；10-Q 只揭露占比，模型以 72% 衍生）"):
    rc6("kd_na", f"  未揭露：{lab}", ["未揭露"], "@", "2026Q3 10-Q、新聞稿、法說皆無數字（已查）；以 k 整體校準代替，無法拆分")
RC.cell(r, 1, "6c. 三條 k 路徑與本模型案例的對應（加權目標價；B）").font = BOLD; r += 1
rc6("kp_lock_g", "長約鎖價於公司指引水準（k0＝指引反解值且不收斂）＝Sens「G2 校準＋k 不收斂」", [SV("k0_ovr_flat|高")], "#,##0.00", "Sens 案例值；高於現價")
rc6("kp_lock", "長約鎖價於目前水準（k 維持已簽合約起始值）＝Sens「k 不收斂」", [SV("k_flat|高")], "#,##0.00", "Sens 案例值")
rc6("kp_spot", "現貨收斂（基準：情境 B，FY2030 k＝k30_B）", [f"=Val!C{VR_['scen']}"], "#,##0.00", "情境 B 目標價（Val 頁）")
rc6("kp_glut", "供給過剩：收斂到持有成本（情境 C，FY2030 k＝k30_C）", [f"=Val!D{VR_['scen']}"], "#,##0.00", "情境 C 目標價（Val 頁）")
RC.cell(r, 1, "6d. 自用 AI：讀法 2 影子效益 vs 可歸因現金流（情境 B；B＝FY2027、C＝FY2028、D＝FY2029）").font = BOLD; r += 1
rc6("ia_shadow", "讀法 2 自用 AI 影子效益（自用新增 GW × 持有成本；假設自用打平資金成本，不是可觀察現金流）", [f"=PL!{c}{PR_['B']['shadow']}" for c in "HIJ"], "#,##0.0", "Derived（假設）")
rc6("ia_oth", "可歸因：SI 其他（Grok／Cursor／X 與廣告）調整後 EBITDA（扣自用增量營運費用後）", [f"=PL!{c}{PR_['B']['e_oth']}" for c in "HIJ"], "#,##0.0", "Derived；已在主模型營收與利潤中，不另加")
rc6("ia_gap", "影子效益 ÷ 可歸因 EBITDA（倍）", [f"=IF({c}{r - 1}>0,{c}{r - 2}/{c}{r - 1},\"可歸因 ≤ 0\")" for c in "BCD"], "0.00",
    "讀法 2 的影子效益相對已可觀察的 AI 產品利潤有多大；倍數越高，主值越依賴假設。讀法 1（只計成本）見 Val 頁")
R6_END = r - 1
# v0.2.7（驗收 M5，B3）：7. 同業可比性（同一估值日 2026-11-06、NTM 口徑；成長、利潤率、槓桿、資本強度並列，不做迴歸：每組 3–5 家）
r += 1
RC.cell(r, 1, f"7. 同業可比性（2026-11-06 收盤 MarketScreener 原值，換到 {PEER_DATE} 收盤：只有市值部分隨股價變，淨負債與 NTM EBITDA 不變〔分離淨負債；外部稽核優化 W3-7，2026-11-23〕；H＝原式〔整個倍數 × 收盤比〕對照；B＝EV／NTM EBITDA、C＝下一年度營收成長、D＝下一年度 EBITDA 率、E＝下一年度淨負債 ÷ EBITDA、F＝FCF ÷ EBITDA〔資本強度代理〕）").font = BOLD; R7 = r; r += 1
hdr(RC, r, ["同業", "EV／NTM EBITDA", "營收成長", "EBITDA 率", "淨負債 ÷ EBITDA", "FCF ÷ EBITDA", "說明", "原式（整個倍數 × 收盤比）對照"]); r += 1
for grp, D in (("Connectivity", PCN), ("SI（只用於讀法 1）", PSI)):
    for p_ in D["peers"]:
        RC.cell(r, 1, f"{grp}：{p_['name']}（{p_['ticker']}）")
        for j, (k_, f_) in enumerate((("ntmEvEbitda", "0.00"), ("salesGrowthNext", "0.0%"), ("ebitdaMarginNext", "0.0%"), ("netDebtToEbitdaNext", "0.00"), ("fcfToEbitdaNext", "0.00"))):
            v_ = p_.get(k_)
            RC.cell(r, 2 + j, v_ if v_ is not None else "未取得").number_format = f_
        RC.cell(r, 7, p_.get("note") or "Derived（賣方共識彙整）")
        RC.cell(r, 8, p_["ntmEvEbitdaScaled"]).number_format = "0.00"; r += 1      # W3-7：原式結果對照
    RC.cell(r, 1, f"  {grp} 中位數"); RC.cell(r, 2, D["median"]).number_format = "0.00"; RC.cell(r, 8, D["medianScaled"]).number_format = "0.00"; r += 1
RC.cell(r, 1, "  對照：本模型 Connectivity 情境 B FY2028 分部調整後 EBITDA 率（C 欄）、FY2027→FY2028 分部營收成長（D 欄）")
RC.cell(r, 3, f"=PL!I{PR_['B']['e_cn']}/PL!I{PR_['B']['conn']}").number_format = "0.0%"
RC.cell(r, 4, f"=PL!I{PR_['B']['conn']}/PL!H{PR_['B']['conn']}-1").number_format = "0.0%"
RC.cell(r, 7, "Starlink 成長遠高於電信同業，倍數取中位數偏保守；成長型對照無可比上市公司（ASTS EBITDA 為負），以 mult_cn_pm ±30% 涵蓋"); r += 1
RC.cell(r, 1, "  資本支出率：MarketScreener 財務頁未列 Capex，未取得；以 FCF ÷ EBITDA 代理。模型現價日與同業報價日同為 " + ("11-20" if PEER_DATE == "2026-11-20" else PEER_DATE[5:]) + "。換價方法（外部稽核優化 W3-7，2026-11-23）：EV 新＝11-06 EV＋11-06 市值 ×（11-20 收盤 ÷ 11-06 參考價 − 1），淨負債與 NTM EBITDA 不變；市值＝EV − 同來源當年度預估淨負債（Connectivity 五家）或股數 × 參考價（NBIS、ORCL 用 MarketScreener 股數，反推淨負債與同來源預估值相符；CRWV 用 Q3 基本加權 559 百萬股）。八家都已分離，沒有仍用整體縮放的同業。原式（整個倍數 × 收盤比）等於假設淨負債跟著股價等比例變動，結果列 H 欄對照"); r += 1
R7_END = r - 1
RC.column_dimensions["A"].width = 76
for c in "BCDEFG": RC.column_dimensions[c].width = 13
RC.column_dimensions["E"].width = 40; RC.column_dimensions["H"].width = 70

# =====================================================================================================
# Sens：一次改一個輸入（整本重算後的加權目標價；make_v02.sh 產生）
SENS_CASES = [
    ("internal_ai_reading", "自用 AI 讀法 1（只計成本）", "lo", None, "讀法 2 → 讀法 1"),
    ("cx_q4", "2026Q4 合併資本支出指引（G1；同時動 FY2027–28 pace）", "lo", "hi", "37.5 → 35／40"),
    ("gw_ye26", "2026 年底名目算力指引（G1）", "lo", "hi", "2.75 → 2.5／3.0 GW"),
    ("mgmt_gw27", "管理層路徑：2027 年底 13 GW（G3）", None, "hi", "FY2027 新增＝13 − 2026 年底；SI 投資＝新增 GW × 每 GW 投資；缺口以新債補"),
    ("k0_cal", "起始倍數改用 2026Q3 實績（前版口徑）", "lo", None, "已簽合約約 3.20 → 2026Q3 實績 1.87"),
    ("ct_4th", "第四份代管合約視為重複、不計", "lo", None, "每月 1.11 → 0（起始倍數約 2.51）"),
] + ([("k0_ovr", "G2 校準：k0 使 2027Q1 合併營收＝35（情境 B）", None, "hi", f"k0 約 3.20 → {G2CAL['k0']:.2f}（三情境同一 k0；FY2030 k 不變）"),
      ("k0_ovr_flat", "G2 校準＋k 不收斂（k0_ovr、conv_k）", None, "hi", f"k0 {G2CAL['k0']:.2f} 維持到 FY2030（conv_k 極大）")] if G2CAL else []) + [
    ("ext_sh", "對外出租占比", "lo", "hi", "72% → 60%／85%（審查第 4 條區間）"),
    ("pace", "SI 名目算力新增速度（只動 pace，不動 Q4）", "lo", "hi", f"{pace0:.2f} → {_plo:.2f}／{_phi:.2f}（Q4 指引 35／40 以同一式推得）" if _plo is not None else "基準 × 2/3／× 1.5"),
    ("selfb", "自建機房比例", "lo", "hi", "90% → 75%／100%"),
    ("k30_B", "情境 B 的 FY2030 k", "lo", "hi", "1.25 → 1.0／2.3（只影響情境 B）"),
    ("k30_A", "情境 A 的 FY2030 k", "lo", "hi", "2.3 → 1.6／3.05（只影響情境 A）"),
    ("k30_all", "三情境 FY2030 k 都維持新約上緣", None, "hi", "2.3／1.25／1.0 → 三情境皆 2.3"),
    ("m_so_adj", "SI 其他 EBITDA 率", "lo", "hi", "校準值 ±10pt"),
    ("g27_nr", "SI 其他收入 FY2027 年增", "lo", "hi", "50% → 25%／80%"),
    ("gl_nr", "SI 其他收入長期成長", "lo", "hi", "15% → 8%／25%"),
    ("cip_si", "在建工程屬 SI 比例（折舊）", "lo", "hi", "85% → 0／100%"),
    ("life_it", "AI IT 折舊年限", "lo", "hi", "6 → 5／7 年"),
    ("nadd_B", "情境 B 的 Starlink FY2027 淨增", "lo", "hi", "5.5M → 4.0M／7.0M（只影響情境 B）"),
    ("g_arpu", "ARPU 年變動", "lo", "hi", "−2% → −5%／0%"),
    ("m_cn", "Connectivity 調整後 EBITDA 率", "lo", "hi", "64% → 58%／70%"),
    ("cx_cn", "Connectivity 資本支出占營收", "lo", "hi", "33% → 25%／40%"),
    ("gl_eg", "企業與政府長期成長", "lo", "hi", "10% → 5%／15%"),
    ("m_spl", "Space FY2030 調整後 EBITDA 率", "lo", "hi", "20% → 5%／30%"),
    ("cx_spl", "Space FY2030 資本支出占營收", "lo", "hi", "30% → 20%／50%"),
    ("nl_27", "FY2027 客戶發射次數", "lo", "hi", "48 → 40／60"),
    ("tax", "有效稅率", "lo", "hi", "12% → 5%／21%"),
    ("wacc_adj", "WACC", "lo", "hi", "−1pt／＋1pt"),
    ("beta", "β", "lo", "hi", "1.3 → 1.1／1.6"),
    ("erp", "股權風險溢酬", "lo", "hi", "4%／6%"),
    ("g_tv", "永續成長 g", "lo", "hi", "2%／4%"),
    ("ronic_sp", "RONIC＝WACC＋5pt", None, "hi", "RONIC＝WACC → WACC＋5pt"),
    ("mult_cn_adj", "Connectivity 倍數：同業區間下緣／上緣", "lo", "hi", f"{CN_MED:.2f}× → {CN_LO:.2f}×（{_cn_lo_t}）／{CN_HI:.2f}×（{_cn_hi_t}）"),
    ("mult_cn_pm", "Connectivity 倍數 ±30%（成長型對照無依據）", "lo", "hi", f"{CN_MED:.2f}× → {CN_MED * 0.7:.2f}×／{CN_MED * 1.3:.2f}×"),
    ("evs_si", "SI 其他 EV／NTM 營收（區間上緣；下緣 5×＝基準）", None, "hi", "5× → 8×"),
    ("mult_si_adj", "讀法 1 自用 AI 營運成本扣除倍數（主值不受影響）", "lo", "hi", "中位數 × 0.7／× 1.4"),
    ("he_all", "Tokenomics IF_HoldEcon 四世代同時", "lo", "hi", "低成本／高成本（k0 隨之重新校準、FY2030 k 固定 → 持有成本同時推動營收）"),
    ("tk_all", "Tokenomics 一致低／高成本（持有成本、營運費用、IT 與機房資本支出、IT 折舊同動）", "lo", "hi", "Tokenomics 低成本／高成本欄"),
    ("conv_k", "k 收斂年數", "lo", "hi", "4 → 2／6 年"),
    ("k_flat", "k 不收斂（三情境 k 維持已簽合約起始值 k0）", None, "hi", "conv_k 極大"),
    ("tax_tv", "終值期稅率 12% 永續（舊口徑）", "lo", None, "21% → 12%"),
    ("tv_alt", "終值改用 FY2032 自由現金流", None, "hi", "價值驅動 → UFCF ×(1＋g)"),
    ("life_fac", "機房折舊年限", "lo", "hi", "20 → 15／25 年"),
    ("phi_0", "資本支出當期折舊比例", "lo", "hi", "0.25 → 0／0.5"),
    ("gl_ads", "X 廣告長期成長", "lo", "hi", "3% → −3%／8%"),
    ("g_nl", "客戶發射次數年增", "lo", "hi", "5% → 0／10%"),
    ("g_rpl", "每次客戶發射收入年增", "lo", "hi", "3% → 0／6%"),
    ("gl_ld", "發射與開發長期成長", "lo", "hi", "8% → 0／15%"),
    ("dil", "股數年稀釋", "lo", "hi", "1% → 0／2%"),
    ("wc_k", "營運資金 ÷ 營收增量", "lo", "hi", "2.8% → 0／10%"),
    ("evs_space", "Space EV／營收", "lo", "hi", "3× → 2×／6×"),
    ("w_dcf", "DCF 權重", "lo", "hi", "50% → 30%／70%"),
    ("r_debt", "新債利率改 Apollo GPU 融資租賃加權利率（8-K 2026-12-04）", None, "hi", "7.10% → 8.28%"),
    ("dil_x", "評價股數加入全部潛在稀釋（績效獎酬、選擇權、RSU、EchoStar 全額）", None, "hi", "13.58＋庫藏股法淨股數 → 15.82 十億股"),
    ("dil_inc", "評價股數不計 RSU 與選擇權（v0.2.6 口徑）", "lo", None, "13.58＋庫藏股法淨股數 → 13.58 十億股"),
    ("fin_constr", "融資受限：FY2027 起建置速度減半（pace × 0.5；驗收 B4）", None, "高", f"pace {pace0:.2f} → {pace0 * 0.5:.2f} GW／年；示意融資不可得時建置內生下降（不做完整內生化）"),
    ("sbc_add", "DCF 加回股權報酬", None, "hi", "不加回 → 加回（稅後）"),
]
def _tkset(case):
    out = []
    for code, nm in (("H100", "h"), ("GB200", "b2"), ("GB300", "b3"), ("VR200", "vr")):
        out += [(f"he_{nm}", tk("IF_HoldEcon", code, case)), (f"opx_{nm}", tk("IF_OpexGW", code, case))]
    out += [("cit_b3", tk("IF_CapexIT", "GB300", case)), ("cit_vr", tk("IF_CapexIT", "VR200", case)), ("cfac", tk("IF_CapexFacility", "VR200", case))]
    out += [(f"dpi_{nm}", tk("IF_DeprIT", code, case)) for code, nm in (("H100", "h"), ("GB200", "b2"), ("GB300", "b3"))]
    return out
SE_SPECIAL = {"k30_all|高": [("k30_A", 2.3), ("k30_B", 2.3), ("k30_C", 2.3)], "he_all|低": [(f"he_{nm}", tk("IF_HoldEcon", code, "低成本")) for code, nm in (("H100", "h"), ("GB200", "b2"), ("GB300", "b3"), ("VR200", "vr"))],
              "he_all|高": [(f"he_{nm}", tk("IF_HoldEcon", code, "高成本")) for code, nm in (("H100", "h"), ("GB200", "b2"), ("GB300", "b3"), ("VR200", "vr"))],
              "tk_all|低": _tkset("低成本"), "tk_all|高": _tkset("高成本"), "k_flat|高": [("conv_k", 1000000)], "fin_constr|高": [("pace", round(pace0 * 0.5, 6))],
              **({"k0_ovr_flat|高": [("k0_ovr", round(G2CAL["k0"], 4)), ("conv_k", 1000000)]} if G2CAL else {})}
SE["A1"] = "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿以 LibreOffice 重算後的加權目標價（Val 頁「目標價（DCF 與 Comparable 加權）」）；由 spacex/make_v02.sh 產生，建置時寫入（數值，屬建置快照）；模型狀態（CURRENT／STALE）與 build_id 見本頁底部"
SE["A2"] = ("相對基準＝情境目標價 ÷ 基準加權目標價 − 1；龍捲風依絕對值排序（HTML）。基準與各案例的其他輸入相同。"
            "lev_max 不列：只影響 CF 頁融資可行性檢查的 WARN 文字，對加權目標價結構上恆為 0。icr_min 不列：只影響 CF 頁融資可行性檢查的 WARN 文字，對加權目標價結構上恆為 0。"
            "v0.2：gw_ye25、gw_ye24 改用 424B4 原文 KPI、不再給區間，故不列；新增 G1（cx_q4、gw_ye26）、G3（管理層 13 GW）、起始倍數口徑、G2 校準（k0_ovr，二修）")
hdr(SE, 3, ["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "說明", "收支關卡 B（五年）", "FY2028 S2 比值（B）", "FY2027 新增舉債（B）", "投資建議"])
r = 4
SE_ROWS = []
for key, lab, lo, hi, note in SENS_CASES:
    for side, val in (("低", lo), ("高", hi)):
        if val is None: continue
        SE.cell(r, 1, f"{lab}：{side}"); SE.cell(r, 2, note); SE.cell(r, 3, side); SE.cell(r, 6, key)
        res = SENS.get(f"{key}|{side}")
        if res is not None:
            c = SE.cell(r, 4, res["tp"]); c.number_format = "#,##0.00"; c.font = BLUE
            SE.cell(r, 5, f"=D{r}/Val!$B${VR_['tp']}-1").number_format = "+0.0%;-0.0%;0.0%"
            for cc, kk in ((8, "gateB"), (9, "s2B"), (10, "plug27B"), (11, "rec")):
                if kk in res:
                    c = SE.cell(r, cc, res[kk]); c.number_format = {"s2B": "0.00", "rec": "@"}.get(kk, "#,##0.0"); c.font = BLUE
        SE.cell(r, 7, "重算值（make_v02.sh）")
        SE_ROWS.append((key, side, val, r)); r += 1
SE_END = r - 1
r += 1
SE.cell(r, 1, "基準加權目標價（Val 頁）"); SE.cell(r, 4, f"=Val!B{VR_['tp']}").number_format = "#,##0.00"; SE_BASE = r
SE.cell(r, 8, f"=CF!C{GATE}").number_format = "#,##0.0"; SE.cell(r, 9, f"=Seg!I{SR['B']['s2']}").number_format = "0.00"
SE.cell(r, 10, f"=CF!H{CR['B']['plug']}").number_format = "#,##0.0"; SE.cell(r, 11, f"=Val!B{VR_['rec']}"); r += 1
SE.cell(r, 1, "敏感度重算時的基準值（應與上一列相同；不同表示敏感度已過期）")
if "base|base" in SENS:
    c = SE.cell(r, 4, SENS["base|base"]["tp"]); c.number_format = "#,##0.00"; c.font = BLUE
    SE.cell(r, 5, f"=D{r}-D{r - 1}").number_format = "0.000"
SE_STALE = r; r += 1
# v0.2.6（驗收 M1，A1）：輸入指紋與模型狀態——指紋＝In 頁 D:F（情境驅動對照以上）數值 × (列 × 3＋欄) 的加總；敏感度重算時記下基準檔的指紋，
# 之後若只在 Excel 改 In 頁而未重跑 make_v02.sh，兩者不同 → STALE（Sens、HTML、README 的數字可能過期）
FP_RNG = f"In!$D$4:$F${IN_LAST}"
SE.cell(r, 1, "輸入指紋（本檔即時重算）"); SE.cell(r, 4, f"=SUMPRODUCT({FP_RNG},ROW({FP_RNG})*3+COLUMN({FP_RNG}))").number_format = "0.000000"
SE_FP = r; r += 1
SE.cell(r, 1, "輸入指紋（敏感度重算時的基準檔）")
if "base|base" in SENS and "fp" in SENS["base|base"]:
    c = SE.cell(r, 4, SENS["base|base"]["fp"]); c.number_format = "0.000000"; c.font = BLUE
r += 1
SE.cell(r, 1, "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 SENS=1 bash spacex/make_v02.sh）").font = BOLD
SE.cell(r, 4, f'=IF(AND(ISNUMBER(D{r - 1}),ABS(D{SE_STALE}-D{SE_BASE})<0.005,ABS(D{r - 2}-D{r - 1})<=0.000000001*MAX(1,ABS(D{r - 1}))),"CURRENT","STALE")')
SE_STATUS = r; r += 1
SE.cell(r, 1, "build_id（README、Sens、HTML 三處相同）"); SE.cell(r, 4, BUILD_ID); SE_BID = r; r += 1
SE.column_dimensions["A"].width = 52; SE.column_dimensions["B"].width = 40; SE.column_dimensions["G"].width = 24

# =====================================================================================================
# Sources
SO["A1"] = "Sources — 來源（編號、文件、日期、網址、標記）"
hdr(SO, 3, ["編號", "文件", "日期", "網址", "標記", "用途"])
SRCS = [
    ("SpaceX 10-Q 2026Q3（Andy 2026-10-30 提供原檔：mag/extract/docs/2026Q3/spacex_2026Q3_10-Q.pdf）", "2026-10-22", "https://ir.spacex.com（SEC 網站本環境不可達）", "Verified",
     "分部、收入拆分、合併損益、現金流、資產負債、債務、承諾、客戶集中、名目算力定義（事實總帳 data/spacex_facts_2026q3.json）"),
    ("SpaceX 2026Q3 財報新聞稿（8-K 附件；mag/extract/docs/2026Q3/spacex_2026Q3_新聞稿.pdf）", "2026-10-20", "https://ir.spacex.com", "Interested-party", "2026Q2 比較欄、KPI（發射、訂戶、ARPU、名目算力）"),
    ("SpaceX 2026Q2 財報新聞稿（WebFetch；PDF 未入庫）", "2026-07", "https://ir.spacex.com", "Interested-party", "2026Q1、2025Q2、1H、Backlog 6-30、Q2 新簽雲端合約 14.1"),
    ("SpaceX 424B4 最終招股書（140 頁；mag/extract/docs/2026Q3/spacex_424B4.pdf；Andy 2026-10-30 提供）", "2026-06", "https://ir.spacex.com（SEC 網站本環境不可達）", "Verified",
     "v0.2：FY2025／FY2024 分部營收、營業利益、調整後 EBITDA、資本支出；名目算力 2024／2025 年底；共同控制追溯重編原句（事實總帳 data/spacex_facts_v02.json；取代 v0.1 媒體轉述）"),
    ("SpaceX 10-Q 2026Q2（150 頁；mag/extract/docs/2026Q3/spacex_2026Q2_10-Q.pdf）", "2026-07", "https://ir.spacex.com", "Verified", "v0.2：Q2 分部（與新聞稿互核）、債務與 Valor、承諾、客戶 B、名目算力、股權報酬"),
    ("SpaceX 2026Q3 法說逐字稿（2026-10-20）與 2026Q2 法說逐字稿（Andy 提供；公開 repo 不入庫，只存數字與 ≤10 字短句）", "2026-10-20／2026-07", "—", "Interested-party",
     "G1 Q4 資本支出 35–40、年底 2.5–3 GW；G2 ARR 1,000 億、2027Q1 營收 33–37；G3 2027 年底 13 GW；G6 Cursor；G7 backlog"),
    (f"Tokenomics 快照 spacex/data/tokenomics_snapshot_{TKV}.json（{TK['source']['file']}，master {TK['source']['commit'][:7]}；與 alphabet/data/ 同一名稱清單）", TK["source"]["extractedAt"], "repo 內（YinchenChang/Tokenomics）", "Derived",
     "IF_HoldEcon、IF_OpexGW、IF_CapexIT／Facility、IF_DeprIT、IF_FacilityGW"),
    ("MarketBeat SPCX 預測頁", "2026-10-29", "https://www.marketbeat.com/stocks/NASDAQ/SPCX/forecast/", "Interested-party", "共識目標價 244.97（46 位）；v0.2.4 現價 143.89 出處"),
    ("Yahoo Finance SPCX 日線", "2026-11-21", "https://query1.finance.yahoo.com/v8/finance/chart/SPCX?range=5d&interval=1d", "Verified", "2026-11-20 收盤 127.79（v0.2.11 現價，closes_20261109_20261120.csv）；11-13 收盤 139.11 為 v0.2.10 現價；11-05 收盤 123.62 為 v0.2.5～v0.2.9 現價"),
    ("Benzinga SPCX 報價", "2026-11-05", "https://www.benzinga.com/quote/SPCX", "Verified", "11-05 4:02 PM 123.58（第二來源）"),
    ("Digrin SPCX 月線", "2026-10-30", "https://www.digrin.com/stocks/detail/SPCX/price", "Derived", "9 月收盤 150.86（評價日股價，單一來源）"),
    ("美國財政部每日殖利率曲線（10 Yr）", "2026-10-27", "https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610", "Verified", "無風險利率 4.99%"),
    ("同業檔 spacex/data/peers_si_20261120.json、peers_connectivity_20261120.json（MarketScreener 2026-11-06 估值頁與財務頁原值，分離淨負債後只把市值部分換到 11-20 收盤〔W3-7〕；spacex/peers_v027.py → peers_v0210.py → px1120_peers.py）", "2026-11-20", "https://www.marketscreener.com", "Derived", "SOTP 倍數（v0.2.7 統一 NTM 口徑）；同業可比性表（Recon 第 7 節）"),
    ("共識檔 spacex/data/consensus_spcx_20261030.json（MarketBeat、Simply Wall St 過期、Shacknews）", "2026-10-30", "repo 內", "Interested-party", "共識目標價、過期年度共識"),
    ("A 段事實總帳報告 spacex/docs/reports/20261030_spacex_v0.1_A段_事實總帳.md", "2026-10-30", "repo 內", "—", "名目算力口徑、Valor、找不到的項目"),
    ("Wattonomics v0.3.3 快照摘錄 spacex/data/wattonomics_c0_v0.3.3.json 與追公式 wattonomics_trace_v0.3.3.json（xai 玩家；只用於 Coord 頁 C0 對帳列，不進模型計算；v0.2.9 由 v0.3.2 換讀）", "2026-11-15", "repo 內（YinchenChang/company-models wattonomics/data）", "Derived／Interested-party", "Coord 頁 F1、F1b、F2"),
]
for i, (doc, dt, url, tag, use) in enumerate(SRCS, 1):
    for j, v in enumerate((f"S{i:02d}", doc, dt, url, tag, use), 1): SO.cell(3 + i, j, v)
for col, w in zip("ABCDEF", [6, 80, 12, 70, 18, 60]): SO.column_dimensions[col].width = w

# =====================================================================================================
# README
RD["A1"] = f"SpaceX（Nasdaq: SPCX，含 xAI）個股模型 {VER}（2026-12-24；build_id {BUILD_ID}；v0.3 起始租金倍數由 2026Q3 實績改用公司已簽合約月費、情境 A 長期倍數 1.6 → 2.3〔會改值〕；v0.2.13 Gemini G-A01 第 20 批〔會改值〕：淨現金橋加計非營業投資 0.950〔10-Q 附註 7、8〕、Apollo GPU 融資租賃 8-K 寫入 r_debt 說明並新增新債利率 8.28% 敏感度；v0.2.12 外部稽核優化第三波〔會改值〕：同業 EV／EBITDA 換價改為分離淨負債〔W3-7〕、Tokenomics 快照 v21.10 → v22.0〔W3-5，所讀名稱數值相同〕，現價不變；v0.2.11 只換現價與同業倍數為 2026-11-20 收盤〔工作單 px1120〕；v0.2.10 只換現價與同業倍數為 2026-11-13 收盤〔工作單 px1113〕；v0.2.9 只改 Coord 頁：改讀 Wattonomics v0.3.3〔xai 2025 年底 GW 吸收公司揭露 0.8 GW〕，名目算力 C0 改「無可比實績（層級值吸收公司揭露）」，對帳中 1→0〔估值不讀層級 GW，數值不變〕；v0.2.8 只改展示層與新增頁〔版面 v1.3、RevDCF、Coord 三層協調；數值不變〕；v0.2.7 依驗收報告：評價股數計入 RSU 與選擇權〔庫藏股法〕、同業統一為 2026-11-06 NTM 口徑、Sens 加融資受限案〔目標價會變〕；v0.2.6 補治理與揭露〔數值不變〕；v0.2.5 只換現價為 2026-11-05 收盤 123.62，目標價不變；v0.2.4 只改展示層：README 頁新增命題分項、白話重點、命題回覆，供 HTML 新版面；v0.2.2／v0.2.3 換 Tokenomics 快照 v21.9／v21.10、外部稽核優化 W3-5〔2026-11-23〕換 " + TKV + "，基準數值同 v0.2.1；2026Q3＋424B4 原文＋2026Q3 法說指引）— 命題模組＋官方營收分部 → 損益表"
RD["A3"] = ("命題：SI 分部的算力投入（9M26 SI 資本支出約 400 億美元、名目算力 1.7 GW）能否由 SI 營收（對外算力出租＋Grok／Cursor／X）回本；"
            "Connectivity（Starlink）現金流與 IPO 資金能支撐多久；加計 AI 折舊與 Cursor 收購獎酬後的每股價值是否高於現價。")
RD["A4"] = "核心問題：FY2028 SI 每 GW 年營收 ÷ Tokenomics 每 GW 年持有成本（與 OpenAI PxQ 頁同口徑）；收支關卡＝FY2026–FY2030 自由現金流合計（扣融資租賃本金與以融資取得 PP&E；Valor 失敗售後租回本金列融資，不扣）。"
VB = lambda k, c="B": f"Val!{c}{VR_[k]}"
PB_ = PR_["B"]
RD["A5"] = f'="投資建議："&{VB("rec")}&"（加權目標價 US$"&TEXT({VB("tp")},"0.00")&"，上檔空間 "&TEXT({VB("up")},"+0.0%;-0.0%")&"；現價 "&TEXT(px,"0.00")&"，2026-11-20 收盤）"'
RD["A6"] = (f'="重點觀察 1：目標價 "&TEXT({VB("tp")},"0.0")&"＝DCF "&TEXT({VB("tpdcf")},"0.0")&"、分部加總 "&TEXT({VB("tpcomp")},"0.0")&" 各半；情境 A／B／C 為 "'
            f'&TEXT({VB("scen")},"0.0")&"／"&TEXT({VB("scen", "C")},"0.0")&"／"&TEXT({VB("scen", "D")},"0.0")&"；市場共識目標價 "&TEXT(cons_tp,"0")&"，現價隱含 NTM EV/EBITDA "&TEXT({VB("mkt_imp")},"0")&" 倍。"')
RD["A7"] = (f'="重點觀察 2：S2 核心問題比值（FY2028 SI 每 GW 年營收 ÷ Tokenomics 持有成本）A／B／C＝"&TEXT({VB("s2")},"0.00")&"／"&TEXT({VB("s2", "C")},"0.00")&"／"&TEXT({VB("s2", "D")},"0.00")'
            f'&"（已簽合約起始值 "&TEXT(k0,"0.00")&"）；SI 名目算力 FY2028 年底 "&TEXT(Thesis!I{T["end"]},"0.0")&" GW，FY2027 SI 投資 "&TEXT(Thesis!H{T["si_inv"]},"0")&"。"')
RD["A8"] = (f'="重點觀察 3：收支關卡（FY2026–2030 自由現金流，收支關卡口徑）B "&TEXT(CF!C{GATE},"0.0")&"（公司口徑 "&TEXT(CF!C{GATE + 1},"0.0")&"），"&CF!C{GATE + 4}'
            f'&"；情境 B 合併營業利益率 FY2028 "&TEXT(PL!I{PB_["om"]},"0.0%")&"（新增 AI 折舊 "&TEXT(PL!I{PB_["da_ai"]},"0.0")&"）。"')
r = 10
RD.cell(r, 1, "驅動 → 推導對照表（每頁輸入、推導量、因果方向）").font = BOLD; r += 1
hdr(RD, r, ["頁", "輸入（In 頁鍵）", "推導量", "因果方向"]); r += 1
DRV = [("Thesis", "gw_0、gw_ye26（G1）、cx_q4 − Space − Connectivity（Q4）→ si_cx_rr → pace（G3）、ext_sh、mix0_*、selfb、k0_cal、ct_ant／ct_goog／ct_4th、Tokenomics IF_HoldEcon／OpexGW／CapexIT／Facility", "SI 名目算力、對外／自用 GW、SI 投資、AI 折舊、自用增量成本、影子效益",
        "SI 投資 ÷ 每 GW 投資 → GW；GW → 投資 → 折舊 → SI 營業利益"),
       ("Seg", "k30_A／B／C、conv_k、g27_nr、gl_nr、gl_ads、nl_*、g_rpl、gl_ld、nadd_A／B／C、g_arpu、gl_eg", "三分部、六條子列、兩條 SI 命題子列、合併營收；非 AI 資本支出",
        "對外 GW × k × 持有成本；發射 × 每次收入；訂戶 × ARPU"),
       ("PL", "m_spl、m_cn、m_so、sbc_*、sbc_cur_left、da_*、tax", "分部調整後 EBITDA、分部營業利益、合併營業利益、淨利、EPS", "分部營收 → EBITDA − 折舊 − 股權報酬 → 營業利益 → EPS"),
       ("CF", "wc_k、cx_cn、cx_spl、fin_sh、mat_*、lease_*、spec_*、min_cash", "公司口徑 FCF、收支關卡口徑 FCF、新債、淨現金", "淨利＋折舊＋SBC − 資本支出 → FCF → 舉債"),
       ("Val", "rf、beta、erp、kd、g_tv、ronic、同業倍數、evs_space、tp_w*、w_dcf", "DCF、分部加總、目標價、上檔空間、投資建議", "無槓桿 FCF 折現＋分部 EBITDA × 倍數 → 情境加權 → 50／50"),
       ("Sens", "In 頁敏感度低／高值", "加權目標價變動", "一次改一個輸入、整本重算")]
for row in DRV:
    for j, v in enumerate(row, 1): RD.cell(r, j, v)
    r += 1
r += 1
RD.cell(r, 1, "本版要點（v0.2.7、v0.2.6；其下為 v0.2.1、v0.2）").font = BOLD; r += 1
for t in ("v0.2.7（2026-11-09 驗收報告採用項，Andy 確認採用規劃書）：評價股數計入 RSU 與選擇權（庫藏股法；扣除已在股權報酬中扣除的 Cursor 收購授予部分；績效獎酬與 EchoStar 股份仍只列 Sens）；Connectivity 與 SI 同業改為同一估值日 2026-11-06、EV／NTM EBITDA，並新增同業可比性表（Recon 第 7 節）；Sens 新增「融資受限：建置速度減半」與「不計 RSU 與選擇權」兩案；支持現價所需的 k 依新基準重解。",
          "v0.2.6（2026-11-09 驗收報告採用項，數值格不變）：build_id 與輸入指紋、模型狀態 CURRENT／STALE（Sens 頁底部，README、HTML 同步）；In、Q 頁每列單一主要標記並新增「來源誘因」欄；Val 頁並列折現期間與持有期間；投資建議改條件式；刪除未查核的小型發射商倍數；Recon 第 6 節：支持現價所需的 k、k 分項、三條 k 路徑對應、自用 AI 影子效益對可歸因利潤；CF 頁融資可行性檢查；README 主要失效條件與風險登錄。",
          "驗收不採用項（見 company-models docs/plan/個股模型驗收_不需驗收項目.md；Drive 個股模型／ 有閱讀副本）：取消 DCF 與 Comparable 加權、驗收者自擬情境機率、開檔雜湊；自用 AI 主值維持讀法 2（Andy 2026-10-27）。",):
    RD.cell(r, 1, t); r += 1
for t in ("v0.2.1 一致性小修：pace 的 SI 投資季速改與 Q4 同法＝Q4 SI 現金資本支出 ÷ (1 − fin_sh)（不再加 9M 以融資取得 PP&E 季均）；分母改 FY2027 新增世代組合每 GW 投資（am_27 GB300／VR200 各半），FY2027 SI 投資＝4 × Q4 26 SI 投資；In 頁 pace 低／高由 build 同一函式產生、check_v02 比對。",
          "G2（2027Q1 營收指引只校準、不硬套）：Andy 2026-10-30 同意（原為預設）。",
          "原文換版（G5）：FY2025 改用 424B4 原文（Space 資本支出 3.832 確認、Connectivity 4.178 解除待核、SI 調整後 EBITDA −1.237）；2025Q4＝FY2025 − 9M25；名目算力 2024 年底 0.3（v0.1 判斷 0.15）。",
          "法說指引入基準（G1）：2026Q4 合併資本支出 37.5（35–40 中值）、2026 年底名目算力 2.75 GW（2.5–3 中值）；FY2027–28 pace 以 Q4 SI 投資年化（G3；v0.2 二修與 Q4 同一拆法，v0.2.1 統一融資算法與分母）。",
          "只作檢查或對照：2027Q1 營收指引 33–37 與 12 月 ARR 1,000 億（G2，Recon 第 5 節）；Musk 2027 年底 13 GW 只列 Sens 管理層路徑案（G3）；k0 以 2026Q2 校準列 Sens（G4）；Cursor、backlog 列 Recon（G6、G7）。",
          "v0.1 遺留小修：分部加總讀法 2 刪除無對應扣除的自用 AI 營運成本加回（讀法 1 改扣）；FY2027 年底淨現金只扣融資租賃年底餘額（不再重扣已付本金）。",
          "沿用 v0.1：官方三分部與子列、SI S&I 以 Customer B 衍生 72% 拆命題子列、k 情境軸、收支關卡口徑（Valor 本金列融資、不扣）、Tesla 合併不建模、EchoStar 頻譜價值中性（G8）。"):
    RD.cell(r, 1, t); r += 1
r += 1
RD.cell(r, 1, "工作表：README → In → Q → Thesis → Seg → PL → CF → Val → Recon → Sens → Sources。藍字＝輸入、黑字＝公式；黃底＝判斷題。建置：bash spacex/make_v02.sh").font = BOLD; r += 1
RD.cell(r, 1, "數字標記：Verified（經查核）／Interested-party（公司或賣方自述）／Analogy／Assumed（給區間）／Derived（換算）。本模型是研究整理，不構成投資建議。")
r += 2
# v0.2.4（Andy 2026-11-05，HTML 版面）：命題分三點、重點觀察白話版；HTML 讀這幾列（A3、A6–A8 原文保留，地圖等下游不受影響）
RD.cell(r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用）").font = BOLD; r += 1
RD.cell(r, 1, "命題：xAI（SI 分部）的巨額算力投資能否回本，以及 Starlink 的現金流與 IPO 資金能撐多久；三個問題如下。"); r += 1
RD.cell(r, 1, "xAI 算力能否回本：SI 分部已投入大量算力（9M26 SI 資本支出約 400 億美元、名目算力 1.7 GW），對外出租算力加上 Grok／Cursor／X 的收入，能否把投資賺回來。"); r += 1
RD.cell(r, 1, "Starlink 撐得住多久：Connectivity（Starlink）賺的現金加上 IPO 募得的資金，能支撐 xAI 的投資多久、何時需要再舉債。"); r += 1
RD.cell(r, 1, "每股值多少：把新增 AI 折舊與 Cursor 收購的獎酬成本算進去之後，每股價值是否仍高於現價。"); r += 1
RD.cell(r, 1, f'="合理價值遠低於現價：我們估每股約 "&TEXT({VB("tp")},"0.0")&" 美元，比現價 "&TEXT(px,"0.00")&" 低 "&TEXT(-{VB("up")},"0%")&"。這是兩種算法各占一半：未來現金流折現約 "&TEXT({VB("tpdcf")},"0.0")&"、分部加總約 "&TEXT({VB("tpcomp")},"0.0")&"（Starlink 用同業倍數、xAI 對外出租用自身現金流折現）；樂觀、基準、保守三種情境分別約 "&TEXT({VB("scen")},"0.0")&"、"&TEXT({VB("scen", "C")},"0.0")&"、"&TEXT({VB("scen", "D")},"0.0")&"。市場分析師平均目標價約 "&TEXT(cons_tp,"0")&"；以現價計，約為 2028 年 EBITDA 的 "&TEXT({VB("mkt_imp")},"0")&" 倍。"'); r += 1
RD.cell(r, 1, f'="xAI 算力仍賺錢，但利潤會被壓縮：每 1 GW 算力一年的收入，以公司已簽合約的月費算，2026 年底約是持有成本的 "&TEXT(k0,"0.00")&" 倍（2026Q3 實績 "&TEXT(rev_gw0/he0,"0.00")&" 倍）；這些合約 2027 年起任一方 90 天通知就能終止，我們假設租金逐步向成本靠攏，到 2028 年三種情境為 "&TEXT({VB("s2")},"0.00")&"、"&TEXT({VB("s2", "C")},"0.00")&"、"&TEXT({VB("s2", "D")},"0.00")&" 倍。規模擴張很快：2028 年底算力約 "&TEXT(Thesis!I{T["end"]},"0.0")&" GW，光 2027 年 xAI 就要投入約 "&TEXT(Thesis!H{T["si_inv"]}*10,"#,##0")&" 億美元（含以融資取得的設備）。"'); r += 1
RD.cell(r, 1, f'="錢不夠，需要再舉債：2026–2030 五年自由現金流合計約 "&TEXT(CF!C{GATE}*10,"#,##0")&" 億美元（依公司口徑、即營運現金減資本支出約 "&TEXT(CF!C{GATE + 1}*10,"#,##0")&" 億），Starlink 的現金與 IPO 資金補不上，結論："&CF!C{GATE + 4}&"。獲利面也被 AI 折舊壓低：2028 年新增 AI 折舊約 "&TEXT(PL!I{PB_["da_ai"]}*10,"#,##0")&" 億美元，整體營業利益率約 "&TEXT(PL!I{PB_["om"]},"0.0%")&"。"'); r += 1
# 命題回覆（Andy 2026-11-05 19:13：敏感度之後、資料狀態之前逐一回答三個命題，與開頭前後呼應）
CB_ = CR["B"]; _ch = CB_["ni"] - 1
_g2 = next(x[3] for x in SE_ROWS if x[0] == "k0_ovr_flat" and x[1] == "高")
_kf = next(x[3] for x in SE_ROWS if x[0] == "k_flat" and x[1] == "高")
_kreq = f'TEXT(Recon!B{RCR["kreq_flat"]},"0.0")' if KRQ and KRQ["flat"]["solved"] else '"（未解）"'
_first = lambda row, cond: f'INDEX(CF!H{_ch}:M{_ch},MATCH(1,INDEX((CF!H{row}:M{row}{cond})*1,0),0))'
RD.cell(r, 1, "命題回覆（HTML 用；依本模型計算回答開頭三個命題）").font = BOLD; r += 1
RD.cell(r, 1, f'="xAI 算力能否回本？答：在我們假設的租金路徑下，以每 GW 看可以回本，但利潤空間逐年收窄；整體能否回本取決於 xAI 自用算力的價值。2028 年每 GW 收入是持有成本（已含折舊與資金成本）的 "&TEXT({VB("s2")},"0.00")&"／"&TEXT({VB("s2", "C")},"0.00")&"／"&TEXT({VB("s2", "D")},"0.00")&" 倍（樂觀／基準／保守），三種情境都大於 1（保守情境到 2030 年降到 1、即打平）；對外出租算力的價值約 "&TEXT({VB("r_v", "C")}*10,"#,##0")&" 億美元（2027 年底時點；基準；樂觀 "&TEXT({VB("r_v")}*10,"#,##0")&"、保守 "&TEXT({VB("r_v", "D")}*10,"#,##0")&"），2028 年 SI 分部營業利益約 "&TEXT(PL!I{PB_["oi_si"]}*10,"#,##0")&" 億美元。但 xAI 自用的算力（訓練 Grok 等）若只算成本、不算效益，基準情境的 DCF 企業價值是 "&TEXT({VB("ev1", "C")}*10,"#,##0")&" 億美元；租金若再往下壓到持有成本以下（k < 1），對外出租也無法回本。"'); r += 1
RD.cell(r, 1, f'="Starlink 撐得住多久？答：撐不住，"&{_first(CB_["plug"], ">0")}&" 就要開始舉債。IPO 後 2026-09-30 現金約 "&TEXT(CF!E{CB_["cend"]}*10,"#,##0")&" 億美元；Connectivity（Starlink）"&CF!H{_ch}&" 的調整後 EBITDA 約 "&TEXT(PL!H{PB_["e_cn"]}*10,"#,##0")&" 億美元，但同年全公司資本支出約 "&TEXT(CF!H{CB_["cx"]}*10,"#,##0")&" 億美元，缺口主要來自 xAI。基準情境需新增舉債 "&CF!H{_ch}&" 約 "&TEXT(CF!H{CB_["plug"]}*10,"#,##0")&" 億、"&CF!I{_ch}&" 約 "&TEXT(CF!I{CB_["plug"]}*10,"#,##0")&" 億、"&CF!J{_ch}&" 約 "&TEXT(CF!J{CB_["plug"]}*10,"#,##0")&" 億美元，"&CF!J{_ch}&" 年底債務本金約 "&TEXT(CF!J{CB_["dend"]}*10,"#,##0")&" 億美元（評價日 "&TEXT(CF!E{CB_["dend"]}*10,"#,##0")&" 億）；自由現金流（收支關卡口徑）要到 "&{_first(CB_["fcf"], ">0")}&" 才轉正，五年合計約 "&TEXT(CF!C{GATE}*10,"#,##0")&" 億美元。"'); r += 1
RD.cell(r, 1, f'="每股值多少？答：每股約 "&TEXT({VB("tp")},"0.00")&" 美元（DCF "&TEXT({VB("tpdcf")},"0.00")&"、Comparable "&TEXT({VB("tpcomp")},"0.00")&" 各半），比現價 "&TEXT(px,"0.00")&" 低 "&TEXT(-{VB("up")},"0%")&"；在 k 依情境路徑收斂、自用 AI 採讀法 2（假設自用打平資金成本）的基準假設下，投資建議為"&{VB("rec")}&"；樂觀、基準、保守三種情境 "&TEXT({VB("scen")},"0.0")&"、"&TEXT({VB("scen", "C")},"0.0")&"、"&TEXT({VB("scen", "D")},"0.0")&" 都低於現價。這已計入新增 AI 折舊（2028 年約 "&TEXT(PL!I{PB_["da_ai"]}*10,"#,##0")&" 億美元）與 Cursor 收購獎酬（尚未認列約 "&TEXT(In!E{IN_ROW["sbc_cur_left"]}*10,"#,##0")&" 億美元，約 "&TEXT(In!E{IN_ROW["sbc_cur_yrs"]},"0.0")&" 年攤完）。若 xAI 每 GW 收入一直維持已簽合約約 "&TEXT(k0,"0.00")&" 倍、不向成本收斂，目標價約 "&TEXT(Sens!D{_kf},"0.0")&"，仍低於現價。反過來算，每 GW 收入要長期維持在持有成本約 "&{_kreq}&" 倍，目標價才等於現價（Recon 第 6 節）；公司 2027Q1 營收指引隱含約 "&TEXT(In!F{IN_ROW["k0_ovr"]},"0.0")&" 倍，若長期維持，目標價 "&TEXT(Sens!D{_g2},"0.0")&"（敏感度「G2 校準＋k 不收斂」）。"'); r += 1
# v0.2.6（驗收 A6、§8、B5、A1）：主要失效條件、風險登錄、模型狀態（HTML 用）
r += 1
RD.cell(r, 1, "主要失效條件（HTML 用；出現下列任一可觀察證據，本模型結論須重估）").font = BOLD; RD_INV = r; r += 1
RD.cell(r, 1, f'="算力出租價格不收斂：公司揭露可驗證的長約單價、利用率與續約條件，顯示每 GW 收入不會向持有成本收斂。只要維持已簽合約約 "&TEXT(k0,"0.00")&" 倍不收斂，目標價即升到約 "&TEXT(Sens!D{_kf},"0.0")&"、離開強力放空；長期維持約 "&{_kreq}&" 倍時目標價等於現價。"'); r += 1
RD.cell(r, 1, f'="自用 AI 有可歸因的回報：Grok／API／Cursor／X 的增量利潤足以覆蓋自用算力全成本（2027 年讀法 2 影子效益約為已可觀察 AI 產品調整後 EBITDA 的 "&TEXT(Recon!B{RCR["ia_gap"]},"0.0")&" 倍）。"'); r += 1
RD.cell(r, 1, f'="融資條件優於模型：外部融資成本與可得量顯著優於模型（模型新債利率 "&TEXT(r_debt,"0.0%")&"、以新債補足最低現金；CF 頁融資可行性檢查情境 B 的 WARN 年數 "&TEXT(CF!D{FINCHK["n"]},"0")&"）。"'); r += 1
r += 1
RD.cell(r, 1, "風險登錄（未進主模型的尾部風險；列出以免默認不存在）").font = BOLD; RD_RISK = r; r += 1
hdr(RD, r, ["風險", "是否建模", "理由", "觀察指標"]); r += 1
for row in (("客戶集中度壓價（Customer B 等大客戶）", "否", "10-Q 只揭露占比，無合約單價與期限", "大客戶續約條件、10-Q 客戶集中揭露"),
            ("供應商議價（NVIDIA 等晶片與記憶體供給）", "否（持有成本讀 Tokenomics）", "設備價格屬 Tokenomics 權威，個股不另估", "Tokenomics 持有成本改版、交期"),
            ("反壟斷／監管（xAI 與 SpaceX、Tesla 關係人交易）", "否", "無可量化輸入", "監管調查、關係人交易揭露"),
            ("衛星頻譜（EchoStar 頻譜交割 2027-11-30）", "部分（現金按成本、價值中性）", "股權對價與頻譜價值同列 Sens", "交割與 FCC 核准"),
            ("國防合約尾部風險（政府合約集中、政策變動）", "否", "Space 分部以成長率代表", "政府合約公告、預算")):
    for j, v in enumerate(row, 1): RD.cell(r, j, v)
    r += 1
r += 1
RD.cell(r, 1, "模型狀態（README、Sens、HTML 三處 build_id 相同；Sens 頁比對輸入指紋）").font = BOLD; RD_STAT = r; r += 1
RD.cell(r, 1, f'="build_id "&Sens!D{SE_BID}&"；模型狀態 "&Sens!D{SE_STATUS}&"（Sens 與 HTML 為建置快照：只在 Excel 改 In 頁而未重跑 bash spacex/make_v02.sh 時顯示 STALE）"'); r += 1
RD.column_dimensions["A"].width = 120; RD.column_dimensions["B"].width = 60; RD.column_dimensions["C"].width = 60; RD.column_dimensions["D"].width = 60
for rr in range(3, 9): RD.cell(rr, 1).alignment = Alignment(wrap_text=True, vertical="top")

import v028_post   # v0.2.8：版面 v1.3 全套＋Coord（只新增，不改既有格）
V28 = v028_post.apply(wb, dict(PR=PR_, VR=VR_, DC=DC, CR=CR, T=T, SR=SR, QR=QR, F=F, TK=TK, TKV=TKV, tk=tk, GEN=GEN, HERE=HERE, SE_ROWS=SE_ROWS, GATE=GATE,
                               SE_BID=SE_BID, SE_STATUS=SE_STATUS, SE_BASE=SE_BASE, SE_STALE=SE_STALE))

if os.environ.get("ROWMAP"):
    json.dump({"T": T, "SR": SR, "PR": PR_, "CR": CR, "VR": VR_, "DC": DC, "GATE": GATE, "SUMROW": SUMROW, "SE_ROWS": SE_ROWS, "SE_BASE": SE_BASE,
               "SE_STALE": SE_STALE, "SE_FP": SE_FP, "SE_STATUS": SE_STATUS, "SE_BID": SE_BID, "FINCHK": FINCHK, "SE_SPECIAL": SE_SPECIAL, "IN_ROW": IN_ROW, "RCR": RCR, "QR": QR, "TH_HDR": TH_HDR, "V28": V28},
              open(os.environ["ROWMAP"], "w", encoding="utf-8"), ensure_ascii=False, indent=0)
_wpx.apply(wb, "spacex")  # 每週換價（tools/weekly_px/README.md）：現價、日期等依 spacex/px_inputs.json 換到最新收盤
wb.save(A.out)
print("saved", A.out)
