# 萬代南夢宮（Bandai Namco Holdings，東證 7832）個股模型 v0.1（遊戲次產業，多分部；樣板 capcom/，分部寫法參照 recruit/、分部 P/S 診斷參照 cyberagent/）
# 官方報告分部＝Toys and Hobby、Digital、Visual and Music（FY3/2024 以前名 IP Production）、Amusement、Other；另有調整額（分部間消除與公司費用）。
# AI 命題只作用於 Digital 分部（家庭用遊戲：銷售本數 × 平均單價；網路內容與其他數位）；其他分部＝上半期實績＋下半期估、之後年增，分部利益＝分部利益率 × 分部營收。
# 用法：python3 build_bandainamco.py raw.xlsx [--sens sens.json] [--set 鍵=值 ...]；再以 LibreOffice 重算（make_v01.sh）。
# 金額：十億日圓（¥B）；銷售本數：百萬本；股數：百萬股；每股與每本單價：日圓。FY＝3 月制，以結束年標示（FY2027＝2026-04～2027-03）。評價日 2026-09-30（最近可得資產負債表）。
# 本版未做先驗（工作單 G 節）。Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics、三層協調：不適用（見 README）。
import sys, os, re, json, argparse, hashlib, datetime, importlib.util
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
HERE = os.path.dirname(os.path.abspath(__file__))
ap = argparse.ArgumentParser(); ap.add_argument("out"); ap.add_argument("--sens"); ap.add_argument("--set", action="append", default=[])
A = ap.parse_args()
_pxp = os.path.join(HERE, "..", "data", "tools", "px.py")
_pxs = importlib.util.spec_from_file_location("swai_px", _pxp); PX = importlib.util.module_from_spec(_pxs); _pxs.loader.exec_module(PX)
PXC = PX.close("BANDAINAMCO"); PXR = PX.rf("JP"); PXF = PX.fx("USDJPY")          # 全批統一市場輸入（G14）；不寫死
PXDS = PXC["date"]; PXDD = datetime.date.fromisoformat(PXDS)
PXCAP = PX.close("CAPCOM")
OVR = {k: float(v) for k, v in (s.split("=", 1) for s in A.set)}   # px_date 以 YYYYMMDD 指定（拆解表的舊日期案）
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
import re as _re
_wd = lambda a, b: sum(1 for i in range(1, (b - a).days + 1) if (a + datetime.timedelta(days=i)).weekday() < 5)   # 相差營業日（只扣週末，同 NETWORKDAYS−1）
RF_LAG = _wd(datetime.date.fromisoformat(PXR["date"]), datetime.date.fromisoformat(PXC["date"]))
RF_FLAG = f"較現價日早 {RF_LAG} 個營業日，" + ("逾 2 個營業日門檻，標示逾期" if RF_LAG > 2 else "未逾期")
RF_NOTE = _re.sub(r"，早現價日[^。]*。", "。", PXR["note"] or "")   # 共用檔備註的「早現價日」是對該檔擷取時的現價日，這裡改用本檔現價日計算
VER = "v0.2"; VDATE = os.environ.get("VDATE", "20261224"); VDATE = f"{VDATE[:4]}-{VDATE[4:6]}-{VDATE[6:]}"
def _bid():
    h = hashlib.sha256()
    for fn in ["build_bandainamco.py", "data/facts_bandainamco.json", "data/tokenomics_snapshot_v22.5.json", "../data/relmult_hist/out/bandainamco.json", f"../data/relmult_hist/out/peer_ps_{PX.DATE}_bandainamco.json", "../data/tools/px.py", os.path.relpath(PX.CLOSES_FILE, HERE), os.path.relpath(PX.PARAMS_FILE, HERE)]:
        h.update(fn.encode()); h.update(open(os.path.join(HERE, fn), "rb").read())
    return f"bandainamco-{VER}-{h.hexdigest()[:10]}"
BUILD_ID = _bid()
FJ = {x["id"]: x for x in json.load(open(os.path.join(HERE, "data/facts_bandainamco.json"), encoding="utf-8"))}
TK = json.load(open(os.path.join(HERE, "data/tokenomics_snapshot_v22.5.json"), encoding="utf-8"))
RM = json.load(open(os.path.join(HERE, "../data/relmult_hist/out/bandainamco.json"), encoding="utf-8"))["groups"]["all"]; RMS = RM["sens"]
PPF = f"peer_ps_{PX.DATE}_bandainamco.json"
PP = json.load(open(os.path.join(HERE, "../data/relmult_hist/out", PPF), encoding="utf-8"))["companies"]["bandainamco"]; PPG = PP["groups"]["all"]; PPP = PPG["peers"]
TKV = TK["source"]["version"]; TKI = TK["items"]
def fv(i): return FJ[i]["value"]
def fsrc(i): return FJ[i]["source"].split("（")[0][:150] + f"（事實總帳 {i}）"
wb = openpyxl.Workbook()
RD = wb.active; RD.title = "README"
IN = wb.create_sheet("In"); HI = wb.create_sheet("Hist"); PL = wb.create_sheet("PL"); CF = wb.create_sheet("CF")
VA = wb.create_sheet("Val"); RC = wb.create_sheet("Recon"); RV = wb.create_sheet("RevDCF"); SE = wb.create_sheet("Sens"); SO = wb.create_sheet("Sources")
def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
def hdr(ws, row, labels, c0=1):
    for j, h in enumerate(labels, c0):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
IV = "公司自揭 KPI／指引／管理層說法：有呈現成長與可達成的誘因"
# ================= Hist（先建；In 的衍生值引用本頁）=================
HI["A1"] = "Hist — 歷史財務（金額 ¥B、銷售本數 百萬本、單價 日圓；公式只引用本頁；來源與標記見各列）。FY2022–FY2026（結束年；3 月制）＝C–G 欄。分部營收為含分部間的總額；FY2022 分部為 FY3/2023 決算短信的新分部重編值"
hdr(HI, 3, ["項目", "單位", "FY2022", "FY2023", "FY2024", "FY2025", "FY2026", "標記", "來源"])
HR = {}
def hrow(key, label, unit, vals, tag, src, scale=1.0, nd=6):
    rr = 4 + len(HR); HR[key] = rr
    HI.cell(rr, 1, label); HI.cell(rr, 2, unit)
    for j, v in enumerate(vals):
        if v is not None: HI.cell(rr, 3 + j, round(v / scale, nd)).font = BLUE
    HI.cell(rr, 8, tag); HI.cell(rr, 9, src)
Y5 = range(2022, 2027)
def fl(pat, ys=Y5): return [FJ.get(pat.format(y), {}).get("value") for y in ys]
SRC_IS = "決算短信 FY3/2022、FY3/2024、FY3/2026（各含前一年對照）；EPS FY2022 為按 2023-04-01 一拆三調整後"
hrow("rev", "合併營收", "¥B", fl("rev.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("cogs", "營業成本", "¥B", fl("cogs.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("gp", "毛利（營收減營業成本）", "¥B", [(a - b) for a, b in zip(fl("rev.fy{}"), fl("cogs.fy{}"))], "Derived", "營收減營業成本（決算短信 FY2026 毛利 531.172 與此一致）", 1000.0)
hrow("sga", "銷管費", "¥B", fl("sga.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("oi", "營業利益", "¥B", fl("oi.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("pti", "稅前利益", "¥B", fl("pti.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("ni", "歸屬母公司淨利", "¥B", fl("ni.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("eps", "EPS（基本；一拆三調整後；日圓）", "日圓", fl("eps.fy{}"), "Verified", "決算短信；FY2022 為原報 422.09 ÷ 3（Derived）", 1.0)
for k, z in (("t", "Toys and Hobby"), ("d", "Digital"), ("v", "Visual and Music（FY3/2024 以前名 IP Production）"), ("a", "Amusement"), ("o", "Other")):
    hrow("s_" + k, z + " 分部營收（含分部間）", "¥B", fl(f"seg.{k}.fy" + "{}"), "Verified", "決算短信（FY2022 為 FY3/2023 短信的新分部重編值）；分部合計加調整額與合併營收差 1–3 百萬日圓＝公司揭露值四捨五入", 1000.0)
hrow("s_adj", "調整額（分部間消除；營收）", "¥B", fl("seg.adj.fy{}"), "Verified", "同上", 1000.0)
for k, z in (("t", "Toys and Hobby"), ("d", "Digital"), ("v", "Visual and Music"), ("a", "Amusement"), ("o", "Other")):
    hrow("pf_" + k, z + " 分部利益", "¥B", fl(f"segpf.{k}.fy" + "{}"), "Verified", "決算短信（FY2024 Digital 6.3 含減損類費用，公司說明未逐項讀）", 1000.0)
hrow("pf_adj", "調整額（未分攤公司費用與消除；利益）", "¥B", fl("segpf.adj.fy{}"), "Verified", "決算短信", 1000.0)
hrow("dep", "折舊攤銷（折舊費用＋商譽攤銷；現金流量表）", "¥B", [(a + b) for a, b in zip(fl("dep.fy{}"), fl("gw.fy{}"))], "Verified", "現金流量表（FY2026 折舊 47.204＋商譽 2.355）", 1000.0)
hrow("capex", "資本支出（有形＋無形固定資產取得之現金支出）", "¥B", fl("capex.fy{}"), "Verified", "現金流量表兩科目合計", 1000.0)
hrow("wc", "營運資金變動（應收、存貨、應付、合約負債；負＝流出）", "¥B", [None, None, None, fv("wc.fy2025"), fv("wc.fy2026")], "Verified", "FY2026 決算短信現金流量表（只取得兩年）", 1000.0)
hrow("divp", "支付股利（現金流量表）", "¥B", fl("divp.fy{}"), "Verified", "現金流量表", 1000.0)
hrow("bb", "庫藏股買回（現金流量表）", "¥B", fl("bb.fy{}"), "Verified", "現金流量表", 1000.0)
hrow("hs", "Digital 家庭用遊戲銷售額", "¥B", [None, None, None, None, fv("dg.home.fy2026")], "Derived", "補足資料 FY3/2026（1,991 億；列標籤依與上半期同列推定，FY2022–25 分不出來，見研究包）")
hrow("hu", "家庭用遊戲銷售本數（公司定義：不含在地化版本）", "百萬本", [None, None, None, None, fv("hu.fy2026")], "Verified", "補足資料 FY3/2026（FY2022–25 欄位標籤遺失，分不出來，見研究包）")
HI.column_dimensions["A"].width = 52; HI.column_dimensions["I"].width = 70
def HC(key, y): return f"Hist!{'CDEFG'[y - 2022]}{HR[key]}"
for nm_, key_ in (("h_rev26", ("rev", 2026)), ("h_ni26", ("ni", 2026)), ("h_s_t26", ("s_t", 2026)), ("h_s_d26", ("s_d", 2026)), ("h_s_v26", ("s_v", 2026)), ("h_s_a26", ("s_a", 2026)), ("h_s_o26", ("s_o", 2026)),
                  ("h_pf_t26", ("pf_t", 2026)), ("h_pf_d26", ("pf_d", 2026)), ("h_pf_v26", ("pf_v", 2026)), ("h_pf_a26", ("pf_a", 2026)), ("h_pf_o26", ("pf_o", 2026)), ("h_pf_adj26", ("pf_adj", 2026)),
                  ("h_adj26", ("s_adj", 2026)), ("h_hs26", ("hs", 2026)), ("h_hu26", ("hu", 2026)), ("h_dep26", ("dep", 2026)), ("h_capex26", ("capex", 2026)), ("h_gp26", ("gp", 2026))):
    dn(nm_, "Hist!$" + "CDEFG"[key_[1] - 2022] + "$" + str(HR[key_[0]]))
# ================= In =================
IN["A1"] = "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁、不進目標價；情境 A／B／C 的驅動見最後一節「情境驅動對照」）。金額 ¥B；銷售本數 百萬本；股數百萬股；每股與每本單價 日圓。標記：Verified／Interested-party／Analogy／Assumed／Derived（Analogy、Assumed 給低／高區間）"
IN["A2"] = f"事實總帳 data/facts_bandainamco.csv；Tokenomics {TKV} 快照 data/tokenomics_snapshot_v22.5.json（只讀 IF_ 名稱）。評價日 2026-09-30、股價基準日 {PXDS}（讀 software_ai/data/px/closes_{PX.DATE}.csv，經 data/tools/px.py）。會計年度以結束年標示（FY2027＝2026-04～2027-03）。"
hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "說明", "來源誘因（Interested-party 列）"])
ROWS = []; INR = {}
def sec(t): ROWS.append(("sec", t))
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, item, unit, lo, base, hi, tag, src, note="", inc=""):
    if tag == "Interested-party" and not inc: inc = IV
    ROWS.append(_tdb.own_row((key, item, unit, lo, base, hi, tag, src, note, inc), __file__, has_src2=False))
D = datetime.date
def ttm_m(k):   # 分部最近四季利益率公式（Derived）：(FY2026 − 上半期 FY2026 ＋ 上半期 FY2027) 利益 ÷ 營收
    return f"=(h_pf_{k}26-pf_{k}_h1py+pf_{k}_h1)/(h_s_{k}26-s_{k}_h1py+s_{k}_h1)"
sec("A. 日期、現價、股數與資產負債")
inp("data_date", "資料截止日", "日期", None, D(2026, 12, 7), None, "Derived", "本代理讀取日（財報實績為 2026-09-30＝FY3/2027 第 2 季；市場輸入 " + PXDS + "）")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDD, None, "Verified", f"software_ai/data/px/closes_{PX.DATE}.csv 列 BANDAINAMCO（{PXDS}）")
inp("val_date", "評價日（最近可得資產負債表日：FY3/2027 第 2 季末）", "日期", None, D(2026, 9, 30), None, "Verified", fsrc("cash.h127"))
inp("tp_date", "目標時點＝EDATE(股價基準日,12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "原則第 10 節第 26 條")
inp("px", f"現價（{PXDS} 收盤）", "日圓", None, PXC["close"], None, "Verified", f"software_ai/data/px/closes_{PX.DATE}.csv 列 BANDAINAMCO（{PXDS}；Yahoo Finance 日線收盤，未還原股利，經 data/tools/px.py）")
inp("usdjpy", f"USD/JPY 即期（{PXF['date']}；只用於把 Tokenomics 的美元 token 成本換成日圓）", "日圓/US$", None, PXF["rate"], None, "Verified", f"software_ai/data/px/closes_{PX.DATE}.csv 列 FX_USDJPY（{PXF['date']}）", "不進營收；營收匯率傳導未建模（公司未揭露匯率假設，見 README 風險登錄）")
inp("sh_now", "流通股數（2026-09-30＝評價日；發行 645.0 減庫藏 3.453817）", "百萬股", None, round(fv("sh.issued") - fv("sh.treas"), 6), None, "Verified", fsrc("sh.issued"), "2026-04-30 已註銷庫藏股 5,000,000 股；公司稱無稀釋股（FY3/2026 決算短信稀釋 EPS 以「－」表示）；股票報酬準備金 1.4 十億日圓，稀釋影響約 0")
inp("cash_0", "現金及存款（2026-09-30；扣除提供擔保的現金）", "¥B", None, f"={fv('cash.h127') / 1000}-{fv('cash.pledged') / 1000}", None, "Derived", fsrc("cash.h127") + "；" + fsrc("cash.pledged"), "決算短信 434.680 減擔保現金 0.639（2026-03-31 值，9-30 未揭露）；現金含已宣告未付的中間股利（見 div_pay）")
inp("sec_0", "投資有價證券（2026-09-30；非營業權益投資，帳面值）", "¥B", 0.0, fv("sec.h127") / 1000, fv("sec.h127") / 1000, "Verified", fsrc("sec.h127"), "計入股權價值；低案＝不計（上市與非上市權益投資帳面不等於可變現價值；依 DCF 規格 3a 可用 Sens 設 0）")
inp("fin_lease", "租賃負債（2026-03-31；流動 4.069＋非流動 12.125）", "¥B", None, f"={fv('lease.c.fy26') / 1000}+{fv('lease.fy26') / 1000}", None, "Verified", fsrc("lease.c.fy26") + "；" + fsrc("lease.fy26"), "有價證券報告書附屬明細表；2026-09-30 決算短信不單列租賃債務，沿用 3-31 值。每 1 十億日圓約影響每股 1.56 日圓（÷ 641.4 百萬股）")
inp("debt_0", "借款（2026-03-31；短期 0.211＋一年內到期長期 0.110＋長期 0.157）", "¥B", None, f"={fv('debt.fy26') / 1000}", None, "Verified", fsrc("debt.fy26"), "2026-09-30 決算短信未單列；以半期報告書現金流量表推估約 0.635（＋0.117＋0.100−0.060），差 0.157 十億日圓約每股 0.2 日圓，未採用")
inp("mi_0", "非控制權益（2026-09-30）", "¥B", None, fv("mi.h127") / 1000, None, "Verified", fsrc("mi.h127"), "G8：只在 DCF 股權橋扣一次；Comparable 用市值口徑的 P/S，倍數已是歸屬股東的市值，不再扣（v0.2 更正）")
inp("div_pay", "已宣告未付中間股利（每股 25 日圓 × 流通股；2026-12-09 起支付；現金 cash_0 內含）", "¥B", None, "=div_int*sh_now/1000", None, "Derived", fsrc("dps.int27"), "評價日現金含此筆，對除息後股東不屬於估值，從股權價值扣除")
inp("div_int", "中間股利（每股；FY2027）", "日圓", None, fv("dps.int27"), None, "Verified", fsrc("dps.int27"), "決算短信公告金額")
sec("B. Digital 分部（AI 命題作用處）：家庭用遊戲＝銷售本數 × 平均單價；網路內容與其他數位＝分部營收減家庭用遊戲")
inp("hu_h1", "FY2027 上半期家庭用遊戲銷售本數（實績）", "百萬本", None, fv("hu.h127"), None, "Verified", fsrc("hu.h127"), "去年同期 22.942（−22%）；49 款含在地化")
inp("hu_h1py", "FY2026 上半期家庭用遊戲銷售本數", "百萬本", None, fv("hu.h126"), None, "Verified", fsrc("hu.h126"))
inp("hs_h1", "FY2027 上半期家庭用遊戲銷售額（實績）", "¥B", None, fv("dg.home.h127"), None, "Verified", fsrc("dg.home.h127"), "公司 890 億；GB 轉載 89.0 互核")
inp("hs_h1py", "FY2026 上半期家庭用遊戲銷售額", "¥B", None, fv("dg.home.h126"), None, "Derived", fsrc("dg.home.h126"), "補足資料單源（927 億）")
inp("hu_h2", "FY2027 下半期家庭用遊戲銷售本數（估）", "百萬本", 14.0, 18.0, 23.0, "Assumed", "上半期 17.908（對去年同期 −22%）；FY2026 下半期 22.931（全年 45.873 減上半期 22.942）；公司 FY2027 預測下半期隱含 19.6（Interested-party，不作基準）", "基準＝FY2026 下半期 × (1 − 22%) ≈ 17.9 取 18.0；低＝再降 22%；高＝持平去年下半期。無下半期發售清單證據")
inp("g_hu", "家庭用遊戲銷售本數年增（FY2028 起，扣 AI 注意力分流前）", "比率", -0.10, 0.0, 0.10, "Assumed", "本數年度波動大（FY2026 45.9、FY2027E 約 35.9），無趨勢證據；FY2022–25 本數欄位標籤遺失，分不出來", "")
inp("asp_h", "家庭用遊戲平均單價（最近四季＝FY2026 全年 − 上半期 FY2026 ＋ 上半期 FY2027 的銷售額 ÷ 本數；日圓/本）", "日圓/本", None, "=(h_hs26-hs_h1py+hs_h1)*1000/(h_hu26-hu_h1py+hu_h1)", None, "Derived", "補足資料：銷售額（FY2026 199.1、上半期 92.7／89.0）與本數（45.873、22.942／17.908）", "FY2026 全年 4,340、上半期 FY2027 4,970；單價含新作與目錄、數位與實體、區域混合")
inp("pi", "IP 定價權：家庭用遊戲單價年變動（排除 AI 侵蝕；FY2028 起）", "比率", -0.04, 0.0, 0.03, "Assumed", "單價：FY2026 4,340、上半期 FY2027 4,970，混合效應大，無趨勢證據；匯率傳導未建模，區間同時涵蓋匯率對日圓單價的影響", "承重 Assumed；可證偽：每本平均單價（補足資料）")
inp("nd_h1", "FY2027 上半期網路內容與其他數位（Digital 分部營收減家庭用遊戲；實績）", "¥B", None, "=s_d_h1-hs_h1", None, "Derived", fsrc("seg.d.h127"), "其中網路內容 105.3（去年同期 117.2，−10%）；其餘為其他數位與分部間")
inp("nd_h1py", "FY2026 上半期網路內容與其他數位", "¥B", None, "=s_d_h1py-hs_h1py", None, "Derived", fsrc("seg.d.h126"))
inp("g_nd_h2", "FY2027 下半期網路內容與其他數位年增（對 FY2026 下半期）", "比率", -0.15, -0.075, 0.0, "Assumed", "上半期年增 −7.5%（Derived）；網路內容 −10.1%（Verified）；下半期延續上半期趨勢為基準", "公司 FY2027 Digital 營收預測 440（Interested-party）含下半期隱含")
inp("g_nd", "網路內容與其他數位年增（FY2028 起，扣 AI 注意力分流前）", "比率", -0.08, 0.0, 0.05, "Assumed", "網路內容 FY2026 全年 228.5、上半期 FY2027 年增 −10%；無長期趨勢證據", "")
sec("C. Digital 成本結構與 AI（公司未揭露開發成本與人數，以下為假設；AI 節省只作用於 Digital 的開發與內容成本）")
inp("gd_s_t", "公司 FY2027 指引：Toys and Hobby 分部營收", "¥B", None, 840.0, None, "Interested-party", "https://www.bandainamco.co.jp/files/ir/financialstatements/pdf/20261110_Presentation_2.pdf 第 7 頁（決算說明資料；分部指引）", "2026-11-10 上半期決算公布")
inp("gd_p_t", "公司 FY2027 指引：Toys and Hobby 分部利益", "¥B", None, 170.0, None, "Interested-party", "https://www.bandainamco.co.jp/files/ir/financialstatements/pdf/20261110_Presentation_2.pdf 第 7 頁（決算說明資料；分部指引）", "2026-11-10 上半期決算公布")
inp("gd_s_d", "公司 FY2027 指引：Digital 分部營收", "¥B", None, 440.0, None, "Interested-party", "https://www.bandainamco.co.jp/files/ir/financialstatements/pdf/20261110_Presentation_2.pdf 第 7 頁（決算說明資料；分部指引）", "2026-11-10 上半期決算公布")
inp("gd_p_d", "公司 FY2027 指引：Digital 分部利益", "¥B", None, 51.0, None, "Interested-party", "https://www.bandainamco.co.jp/files/ir/financialstatements/pdf/20261110_Presentation_2.pdf 第 7 頁（決算說明資料；分部指引）", "2026-11-10 上半期決算公布")
inp("md_d", "Digital 分部利益率（公司 FY2027 指引；全期持平）", "比率", 0.07, "=gd_p_d/gd_s_d", 0.14, "Interested-party", "https://www.bandainamco.co.jp/files/ir/financialstatements/pdf/20261110_Presentation_2.pdf 第 7 頁（決算說明資料；分部指引）", "指引 51.0 ÷ 440.0；v0.1.1 用最近四季 10.2%（列 Sens 案 md_ttm）；歷年 FY2026 11.9%、FY2025 15.0%、FY2024 1.7%（含減損類費用）、FY2023 12.8%；低／高＝較早年度與近年區間")
inp("dev_sh", "開發與內容成本占 Digital 營收（AI 節省的作用基數）", "比率", 0.25, 0.35, 0.45, "Assumed", "公司未揭露遊戲開發成本（補足資料「ゲームコンテンツ開発等に係る支出」欄為「−」）；Digital 分部成本率約 90%（營收 − 利益）", "承重度低：AI 節省 1.5%／年 × 0.35 ≈ 0.5% 營收／年；可證偽：Digital 分部利益率走勢")
inp("vc_d", "Digital 變動成本率（平台費、版稅、宣傳；營收損失時隨之減少的成本）", "比率", 0.15, 0.25, 0.35, "Assumed", "未揭露；Capcom 樣板以其他營業成本率＋宣傳費率近似", "")
inp("dev_hc", "Digital 開發與內容人員數（AI 推論成本的用量基數）", "人", 2500.0, 4000.0, 6000.0, "Assumed", "Digital 分部人員數未揭露（未找到）", "只決定推論成本；占營收約 0.01% 量級，不重大")
tf, tc, td, tm = (TKI[n]["values"] for n in ("IF_TaskTokFresh", "IF_TaskTokCached", "IF_TaskTokDec", "IF_TaskTokMult"))
def blend(t): return (tf[0] * TKI[f"IF_PriceFresh_{t}"]["values"] + tc[0] * TKI[f"IF_PriceCached_{t}"]["values"] + td[0] * TKI[f"IF_PriceOut_{t}"]["values"]) / (tf[0] + tc[0] + td[0])
inp("chat_tok", "一般聊天每次請求總 token（新鮮＋快取＋decode）", "tok", None, tf[0] + tc[0] + td[0], None, "Derived", f"Tokenomics {TKV} IF_TaskTokFresh／Cached／Dec 第 1 欄加總（快照 data/tokenomics_snapshot_v22.5.json）")
inp("tok_mult", "每個開發工具任務的 token 倍數（相對一般聊天）", "倍", tm[1], tm[2], tm[3], "Analogy", f"Tokenomics {TKV} IF_TaskTokMult：0.1 小時任務 {tm[1]:.2f}、0.5 小時任務 {tm[2]:.1f}、2 小時任務 {tm[3]:.1f}", "公司未揭露（未找到）；以 0.5 小時人類任務類比")
inp("ptok", "向模型商購買的 token 市價（依一般聊天的新鮮／快取／輸出 token 比例混合；Luna／Terra／Sol 三層）", "US$/百萬 token", blend("Luna"), blend("Terra"), blend("Sol"), "Analogy", f"Tokenomics {TKV} IF_PriceFresh／Cached／Out（Luna／Terra／Sol）", "選哪一層屬類比；公司未揭露採用何種模型。全成本 IF_FullCostDefault 只是模型商成本下限，不用")
inp("tpd", "每名開發人員每年 AI 工具任務數", "任務/人年", 200.0, 1500.0, 6000.0, "Assumed", "公司未揭露（未找到）", "承重度低：基準成本占營收約 0.01%；上緣 6,000 仍低於 0.1%")
sec("D. 其他分部（上半期實績進 FY2027；下半期＝FY2026 下半期 ×（1＋年增）；FY2028 起年增；分部利益＝最近四季分部利益率 × 分部營收，全期持平）")
H1 = {"t": "Toys and Hobby", "d": "Digital", "v": "Visual and Music", "a": "Amusement", "o": "Other"}
for k, z in H1.items():
    inp(f"s_{k}_h1", f"{z} 分部營收（FY2027 上半期實績；含分部間）", "¥B", None, fv(f"seg.{k}.h127") / 1000, None, "Verified", fsrc(f"seg.{k}.h127"))
    inp(f"s_{k}_h1py", f"{z} 分部營收（FY2026 上半期；含分部間）", "¥B", None, fv(f"seg.{k}.h126") / 1000, None, "Verified", fsrc(f"seg.{k}.h126"))
    inp(f"pf_{k}_h1", f"{z} 分部利益（FY2027 上半期實績）", "¥B", None, fv(f"segpf.{k}.h127") / 1000, None, "Verified", fsrc(f"segpf.{k}.h127"))
    inp(f"pf_{k}_h1py", f"{z} 分部利益（FY2026 上半期）", "¥B", None, fv(f"segpf.{k}.h126") / 1000, None, "Verified", fsrc(f"segpf.{k}.h126"))
inp("g_t_h2", "Toys and Hobby FY2027 下半期年增（公司全年指引減上半期實績，對 FY2026 下半期 356.1）", "比率", 0.0, "=(gd_s_t-s_t_h1)/(h_s_t26-s_t_h1py)-1", 0.25, "Interested-party", "https://www.bandainamco.co.jp/files/ir/financialstatements/pdf/20261110_Presentation_2.pdf 第 7 頁（決算說明資料；分部指引）", "全年指引 840.0 減上半期實績；v0.1.1 用 12%（取上半期年增的約 40%，衰減速度無證據，列 Sens 案 md_ttm）；公司指引一貫保守（FY2026 年初營收指引低於實績 11%）；可證偽：FY2027 第 3 季 Toys and Hobby 營收年增（2027-02 決算）")
inp("g_t", "Toys and Hobby 年增（FY2028 起）", "比率", -0.05, 0.03, 0.08, "Assumed", "FY2023–26 年增 19.7%、14.0%、17.1%、12.9%；FY2027E 約 +20%；IP（Gundam、ONE PIECE、DRAGON BALL）高位，持續性無證據", "承重 Assumed；可證偽：IP 別銷售（Gundam 上半期 1,223 億，去年同期 1,272 億）")
inp("md_t", "Toys and Hobby 分部利益率（公司 FY2027 指引；全期持平）", "比率", 0.17, "=gd_p_t/gd_s_t", 0.24, "Interested-party", "https://www.bandainamco.co.jp/files/ir/financialstatements/pdf/20261110_Presentation_2.pdf 第 7 頁（決算說明資料；分部指引）", "指引 170.0 ÷ 840.0；v0.1.1 用最近四季 21.2%，含一次性關稅退還 4.2 十億日圓與上半期旺季（列 Sens 案 md_ttm）；歷年 FY2023–26 13.3%、15.4%、17.1%、18.8%；承重；可證偽：分部利益率（每季決算短信）")
inp("g_v_h2", "Visual and Music FY2027 下半期年增", "比率", -0.05, 0.0, 0.08, "Assumed", "上半期 +1.8%", "")
inp("g_v", "Visual and Music 年增（FY2028 起）", "比率", 0.0, 0.03, 0.08, "Assumed", "FY2023–26 年增 2.2%、0.9%、10.0%、5.3%", "")
inp("md_v", "Visual and Music 分部利益率（最近四季；全期持平）", "比率", 0.08, ttm_m("v"), 0.13, "Derived", "FY2023–26 13.0%、12.2%、13.0%、12.8%；上半期 FY2027 8.7%", "")
inp("g_a_h2", "Amusement FY2027 下半期年增", "比率", 0.0, 0.05, 0.10, "Assumed", "上半期 +10.8%；日本既存店 109.7%（Verified）；下半期新店與既存店成長回歸為假設", "")
inp("g_a", "Amusement 年增（FY2028 起）", "比率", 0.0, 0.03, 0.06, "Assumed", "FY2023–26 年增 27.0%、14.4%、18.2%、8.0%（逐年放緩）", "")
inp("md_a", "Amusement 分部利益率（最近四季；全期持平）", "比率", 0.05, ttm_m("a"), 0.08, "Derived", "FY2023–26 5.8%、5.7%、6.0%、6.6%", "")
inp("g_o_h2", "Other FY2027 下半期年增", "比率", -0.05, 0.05, 0.15, "Assumed", "上半期 +21.1%；基準取較低", "")
inp("g_o", "Other 年增（FY2028 起）", "比率", -0.03, 0.02, 0.06, "Assumed", "FY2023–26 年增 13.2%、3.3%、11.9%、7.6%", "")
inp("md_o", "Other 分部利益率（最近四季；全期持平）", "比率", 0.03, ttm_m("o"), 0.10, "Derived", "FY2023–26 3.7%、3.1%、4.6%、7.2%；公司 FY2027 預測 3.0%（Interested-party）", "")
inp("elim_r", "分部間消除（營收）占分部營收合計（最近四季）", "比率", None, "=-(h_adj26-adj_h1py+adj_h1)/(h_s_t26-s_t_h1py+s_t_h1+h_s_d26-s_d_h1py+s_d_h1+h_s_v26-s_v_h1py+s_v_h1+h_s_a26-s_a_h1py+s_a_h1+h_s_o26-s_o_h1py+s_o_h1)", None, "Derived", "決算短信：調整額 FY2026 −89.5、上半期 FY2026 −40.4、上半期 FY2027 −48.7（十億日圓）", "會計恆等式（分部營收含分部間），只影響合併營收；歷史 FY2023–26 為 6.0%、6.0%、6.2%、6.2%（Derived）")
inp("adj_r", "未分攤公司費用與消除（利益）占合併營收（最近四季）", "比率", -0.015, "=(h_pf_adj26-pfadj_h1py+pfadj_h1)/(h_rev26-h1_rev_py+h1_rev)", -0.009, "Derived", "決算短信：調整額 FY2025 −12.4、FY2026 −19.2；上半期 FY2027 −7.6；公司 FY2027 預測 −18.5（Interested-party）", "")
inp("gm_r", "合併毛利率（最近四季；只用於拆營業成本與營業費用，營業利益由分部加總決定）", "比率", None, "=(h_gp26-gp_h1py+gp_h1)/(h_rev26-h1_rev_py+h1_rev)", None, "Derived", "決算短信：毛利 FY2026 531.2、上半期 FY2026 262.3、上半期 FY2027 300.1", "不影響估值；營業費用為平衡項")
inp("nonop", "營業外與特別損益淨額（稅前利益減營業利益；年）", "¥B", 0.0, fv("pti.fy2026") / 1000 - fv("oi.fy2026") / 1000, 16.6, "Derived", "FY2026 稅前 197.7 − 營業利益 189.5 ＝ 8.2；上半期 FY2027 142.6 − 134.3 ＝ 8.3（年化 16.6 為高案）；FY2025 3.9", "")
sec("E2. 上半期實績（供 DCF 下半期欄與 Recon；FY2027 下半期＝全年模型值減上半期實績）")
inp("h1_rev", "FY2027 上半期營收（實績）", "¥B", None, fv("rev.h127") / 1000, None, "Verified", fsrc("rev.h127"))
inp("h1_rev_py", "FY2026 上半期營收（實績）", "¥B", None, fv("rev.h126") / 1000, None, "Verified", fsrc("rev.h126"))
inp("h1_oi", "FY2027 上半期營業利益（實績）", "¥B", None, fv("oi.h127") / 1000, None, "Verified", fsrc("oi.h127"))
inp("h1_oi_py", "FY2026 上半期營業利益（實績）", "¥B", None, fv("oi.h126") / 1000, None, "Verified", fsrc("oi.h126"))
inp("h1_ni", "FY2027 上半期歸屬淨利（實績）", "¥B", None, fv("ni.h127") / 1000, None, "Verified", fsrc("ni.h127"))
inp("adj_h1", "調整額（分部間消除；營收）FY2027 上半期", "¥B", None, fv("seg.adj.h127") / 1000, None, "Verified", fsrc("seg.adj.h127"))
inp("adj_h1py", "調整額（分部間消除；營收）FY2026 上半期", "¥B", None, fv("seg.adj.h126") / 1000, None, "Verified", fsrc("seg.adj.h126"))
inp("pfadj_h1", "調整額（利益）FY2027 上半期", "¥B", None, fv("segpf.adj.h127") / 1000, None, "Verified", fsrc("segpf.adj.h127"))
inp("pfadj_h1py", "調整額（利益）FY2026 上半期", "¥B", None, fv("segpf.adj.h126") / 1000, None, "Verified", fsrc("segpf.adj.h126"))
inp("gp_h1", "毛利 FY2027 上半期", "¥B", None, fv("gp.h127") / 1000, None, "Verified", fsrc("gp.h127"))
inp("gp_h1py", "毛利 FY2026 上半期", "¥B", None, fv("gp.h126") / 1000, None, "Verified", fsrc("gp.h126"))
inp("h1_ni_py", "FY2026 上半期歸屬淨利（實績）", "¥B", None, fv("ni.h126") / 1000, None, "Verified", fsrc("ni.h126"))
sec("F. 稅、股東回饋與現金流")
inp("te", "有效稅率（FY2026 所得稅 ÷ 稅前利益；FY2025 29.7%、上半期 FY2027 29.7%）", "比率", 0.26, "=" + str(fv("tax.fy2026")) + "/" + str(fv("pti.fy2026")), 0.31, "Derived", "決算短信 FY3/2026：所得稅 56,773 ÷ 稅前 197,699", "")
inp("payout", "配息率（占歸屬淨利）", "比率", 0.30, fv("payout.fy26"), 0.45, "Derived", fsrc("payout.fy26"), "FY2025 35.9%、FY2026 33.6%；公司政策：總還元性向 50% 以上、DOE 下限 3.60%（有價證券報告書 FY3/2026）；模型基準沿用實際配息率，未計庫藏股買回")
inp("bb", "庫藏股買回（每年）", "¥B", 0.0, 0.0, 25.0, "Assumed", "FY2024–26 現金流量表買回 17.2、35.0、24.8；上半期 FY2027 庫藏股數無增（只有註銷）；未宣告買回，基準 0", "不進估值（只影響股數與 EPS）")
inp("capex_r", "資本支出占營收（FY2026 實績；全期持平）", "比率", 0.030, "=h_capex26/h_rev26", 0.040, "Derived", "FY2023–26：3.4%、3.3%、3.4%、3.4%；FY2027 公司計畫設備投資 53.0（約 3.6%，Interested-party）", "")
inp("dan_r", "折舊攤銷（含商譽攤銷）占營收（FY2026 實績；全期持平）", "比率", 0.030, "=h_dep26/h_rev26", 0.040, "Derived", "FY2023–26：3.1%、3.9%、3.4%、3.7%；FY2027 公司計畫折舊 50.0（Interested-party）", "")
inp("nwc_k", "營運資金增加 ÷ 營收增量（FY2025、FY2026 兩年合計）", "倍", 0.0, f"=-({HC('wc', 2025)}+{HC('wc', 2026)})/(h_rev26-{HC('rev', 2024)})", 0.13, "Derived", "現金流量表四科目（應收、存貨、應付、合約負債）FY2026 −13.6、FY2025 +3.4；只取得兩年；高＝FY2026 單年 0.13", "")
inp("sbc_r", "未計入營業利益的股票薪酬占營收（Sens 用）", "比率", 0.0, 0.0, 0.003, "Assumed", "股票薪酬未單獨揭露（未找到）；股票報酬準備金增減 FY2025 +0.96、FY2026 −0.05（十億日圓），占營收 ≤0.08%", "基準 0")
sec("G. 折現率與目標價規則")
inp("rf", f"無風險利率（日本 10 年期公債，{PXR['date']}）", "比率", None, PXR["value"], None, PXR["tag"], PXR["source"], f"讀 market_params_{PX.DATE}.json；{RF_NOTE}{RF_FLAG}")
inp("beta_sa", "Beta：stockanalysis（5 年；本公司來源 1，2026-10-21）", "—", None, fv("beta.sa"), None, "Verified", fsrc("beta.sa"))
inp("beta_yf", "Beta：Yahoo Finance（5 年月；本公司來源 2，2026-11-25）", "—", None, fv("beta.yf"), None, "Verified", fsrc("beta.yf"), "investing.com 頁面抓取失敗（client_error），改用 Yahoo Finance 作第二來源")
pb = sorted(fv(f"peer.beta.{t}") for t in ("capcom", "nintendo", "konami", "squareenix", "koeitecmo", "nexon", "ttwo")); pbm = pb[len(pb) // 2]
inp("beta_peer", "同業 Beta 中位數（七家；本公司 Beta 的替代來源）", "—", None, pbm, None, "Derived", "5 年 Beta（逐家）：" + "、".join(f"{n} {fv('peer.beta.' + t):.3g}" for n, t in (("Capcom", "capcom"), ("任天堂", "nintendo"), ("Konami", "konami"), ("Square Enix", "squareenix"), ("Koei Tecmo", "koeitecmo"), ("Nexon", "nexon"), ("Take-Two", "ttwo"))) + f"；中位 {pbm:.2f}" + "（事實總帳 peer.beta.*，數值取自 Capcom 事實總帳）", "本公司兩個來源的原始 Beta 只有 0.13、0.14，與業務風險不符，v0.2 起改借同業中位；偏離 DCF 規格第 2 節的一般做法，本公司 Beta 的結果列 Sens（beta 取低值）")
inp("beta", "Beta（同業七家中位數做 Blume 調整：0.67×原值＋0.33）", "—", 0.42, "=0.67*beta_peer+0.33", 1.0, "Analogy", "事實總帳 peer.beta.*（七家遊戲公司 5 年 Beta 的中位數）", "v0.1.1 用本公司兩來源 Blume 調整後中位 0.42；原始值 0.13–0.14 等於幾乎沒有市場風險，會把 WACC 壓到 4.8%；低＝本公司來源 Blume 調整後的值，高＝1.0（市場）")
inp("wacc_adj", "WACC 加減（Sens 用，基準 0）", "pp", -0.01, 0.0, 0.01, "Assumed", "DCF 規格第 4 節：WACC ±1pt")
inp("erp", "股權風險溢酬", "比率", 0.04, 0.05, 0.06, "Assumed", "DCF 規格預設 5%")
inp("g_tv", "永續成長率（RONIC＝WACC）", "比率", 0.01, 0.02, 0.03, "Assumed", "DCF 規格預設 3%、敏感度 2–4%；日圓名目取 2% 並寫明")
inp("w_dcf", "DCF 權重（Comparable 為 1 減本值）", "比率", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節預設各半")
RMSRC = "software_ai/data/relmult_hist/out/bandainamco.json（groups.all；方法 v2；窗口 20 季）"
# 相對倍數（統一規則 G3）：兩讀數幾何平均若落在本公司最近 20 季實際相對 P/S 的範圍外，夾回範圍邊界。
RMN, RMX = RM["ps_stats"]["min"], RM["ps_stats"]["max"]
inp("rm_geo", "相對倍數原始讀數（PS 與 PSG 兩讀數幾何平均 geo_base；未夾住）", "倍", None, RM["geo_base"], None, "Derived", RMSRC, "base_source：" + RM["base_source"] + "。成長比兩邊都用最近四季（TTM）：同業缺同期間的未來一年營收；若改用本公司 FY2028E 年增（情境 B 低於 2%），規格第 5 節第 4 條要求 PSG 記 N/M、只用 PS 讀數，結果就是 Val 頁「只用 PS 讀數」一列")
inp("rm_min", "本公司相對 P/S 最近 20 季最低", "倍", None, RMN, None, "Derived", RMSRC, "ps_stats.min")
inp("rm_max", "本公司相對 P/S 最近 20 季最高", "倍", None, RMX, None, "Derived", RMSRC, "ps_stats.max")
inp("cm_adj", "相對倍數 rel_mult（本公司 ÷ 同業中位；geo_base 夾在最近 20 季相對 P/S 的最低與最高之間）", "倍", min(RM["geo_base"], RMN), "=MIN(MAX(rm_geo,rm_min),rm_max)", RMX, "Derived", RMSRC,
    "低＝未夾住的 geo_base（低於 20 季最低）；高＝20 季最高。同業 7 家：Capcom、任天堂、Konami、Square Enix、Koei Tecmo、Nexon、Take-Two（全為純遊戲公司）；Comparable 主腿為 P/S 口徑（G6）")
inp("rel_dg", "Digital 分部相對倍數（Comparable 的分部加總讀數：Digital 營收占比部分用本值，其餘分部用 cm_adj；基準＝cm_adj，即與全公司單一倍數相同；高案＝1.00＝Digital 與遊戲同業同倍數）", "倍", min(RM["geo_base"], RMN), "=cm_adj", 1.0, "Assumed", "分部沒有自己的市值，取不到分部歷史相對序列；只有 Digital 有同業（日本遊戲 7 家），其餘分部在資料檔沒有同業（見 README「分部加總診斷」）", "高案只是上界讀數，不是估值依據")
inp("rm_ps", "PS 相對值讀數（20 季中位數；Sens 案 ps_only）", "倍", None, RM["ps_reading"], None, "Derived", RMSRC, "PS＝市值÷TTM 營收；範圍 %.2f–%.2f" % (RM["ps_stats"]["min"], RM["ps_stats"]["max"]))
inp("rm_psg", "PSG 相對值讀數（%d 季有效點；Sens 案 psg_only）" % RM["psg_stats"]["n"], "倍", None, RM["psg_reading"], None, "Derived", RMSRC, "PSG＝PS÷TTM 營收年增(pt)；範圍 %.2f–%.2f" % (RM["psg_stats"]["min"], RM["psg_stats"]["max"]))
inp("rm_psgm", "PSG 相對值中位數（未乘成長比）", "倍", None, RM["psg_stats"]["median"], None, "Derived", RMSRC, "PSG 讀數＝本值 × 成長比")
inp("rm_gco", "本公司 TTM 營收年增（%s；與同業中位同一季）" % RM["growth_ratio"]["quarter"], "比率", None, RM["growth_ratio"]["company_g"], None, "Derived", RMSRC, "TTM（NTM 未取得）")
inp("rm_gpe", "同業中位 TTM 營收年增（%s；方法 v2 取同業有值達門檻的最近季）" % RM["growth_ratio"]["quarter"], "比率", None, RM["growth_ratio"]["peer_median_g"], None, "Derived", RMSRC, "%d 家同業有該季資料點（門檻 %d；%s）" % (RM["growth_ratio"]["n_peers"], RM["growth_ratio"]["threshold"], RM["growth_ratio"]["quarter_rule"]))
inp("rm_gr", "成長比（本公司年增 ÷ 同業中位年增）", "倍", None, RM["growth_ratio"]["value"], None, "Derived", RMSRC, "解釋 PS 與 PSG 兩讀數分歧")
inp("rm_div", "兩讀數分歧度（|PS 讀數 − PSG 讀數| ÷ PS 讀數；divergence_gt_30pct＝" + str(RM["divergence_gt_30pct"]) + "）", "比率", None, RM["divergence"], None, "Derived", RMSRC, "超過 30% 要在 README 與 HTML 寫原因")
inp("sbc_ab", "SBC 加回對照：股票薪酬占營收（未單獨揭露；取準備金增減上界近似 0.08%）", "比率", 0.0, 0.0008, 0.003, "Assumed", fsrc("sbc.res"), "只用於 Val 對照列，不進加權目標價")
PPSRC = f"software_ai/data/relmult_hist/out/{PPF}（companies.bandainamco；Derived：{PXDS} 收盤市值÷最新 TTM 營收；股數與 TTM 營收見 data/px/peer_fundamentals_{PX.DATE}.csv）"
import csv as _csv, glob as _glob
_pf = os.path.join(HERE, "..", "data", "px", f"peer_fundamentals_{PX.DATE}.csv")
if not os.path.exists(_pf): _pf = sorted(_glob.glob(os.path.join(HERE, "..", "data", "px", "peer_fundamentals_*.csv")))[-1]
PFD = {r["代號"]: r for r in _csv.DictReader(open(_pf, encoding="utf-8-sig"))}
def _qe(tk): return PFD[tk]["TTM 營收季末"].split("（")[0].strip()
def _qx(tk): return "（" + PFD[tk]["TTM 營收季末"].split("（", 1)[1] if "（" in PFD[tk]["TTM 營收季末"] else ""
TTMQ = {tk: f"TTM 營收季末 {_qe(tk)}{_qx(tk)}（備註見共用檔 peer_fundamentals）" for tk in ("NINTENDO", "KONAMI", "SQUAREENIX", "CAPCOM", "KOEITECMO", "NEXON", "TTWO")}
OWN_TTM = float(PFD["BANDAINAMCO"]["最新 TTM 營收（百萬）"]) / 1000; OWN_QE = _qe("BANDAINAMCO")
CAP_SH = float(PFD["CAPCOM"]["股數（百萬）"])
for key, nm, tk in (("capc", "Capcom", "CAPCOM"), ("nint", "任天堂", "NINTENDO"), ("kona", "Konami", "KONAMI"), ("sqex", "Square Enix", "SQUAREENIX"),
                    ("koei", "Koei Tecmo", "KOEITECMO"), ("nexo", "Nexon", "NEXON"), ("ttwo", "Take-Two", "TTWO")):
    stale = tk in PPG["stale"]
    gaap = "US GAAP" if tk == "TTWO" else "日本會計準則／IFRS（未逐家核對；P/S 不受會計準則差異影響）"
    inp("ps_" + key, f"同業 P/S（TTM）：{nm}（{PXDS}；{gaap}" + ("；逾期" if stale else "") + "）", "倍", None, PPP[tk], None, "Derived", PPSRC,
        f"價格日 {PXDS}，" + ("逾期" if stale else "未逾期") + f"；{TTMQ[tk]}")
inp("ps_med", "同業 P/S 中位數（七家；Comparable 主腿；Sens 案改為資料庫最近一季中位）", "倍", None, "=MEDIAN(ps_capc,ps_nint,ps_kona,ps_sqex,ps_koei,ps_nexo,ps_ttwo)", None, "Derived", PPSRC, "資料庫 %s 季末中位（%d 家有點）為 %.2f（對照案 ps_db）；G7；逾期家數 %d" % (PPG["db_last_quarter"]["q"], PPG["db_last_quarter"]["n_peers"], PPG["db_last_quarter"]["median"], PPG["n_stale"]))
inp("ps_db", "對照：同業 P/S 資料庫最近一季（%s）中位數（Sens 案用）" % PPG["db_last_quarter"]["q"], "倍", None, PPG["db_last_quarter"]["median"], None, "Derived", PPSRC, "季末列，%d 家同業有該季資料點，相對現價日逾期" % PPG["db_last_quarter"]["n_peers"])
inp("ps_cp", f"本公司 P/S（TTM；{PXDS}；共用檔用 TTM 營收 " + f"{OWN_TTM:,.1f}" + " 十億日圓＝" + OWN_QE + " 季末）", "倍", None, PP["own_ps"], None, "Derived", PPSRC, "共用檔 TTM 營收季末 " + OWN_QE + "；以 2026-09-30 TTM（FY2026 1,348.2＋上半期 FY2027 728.5−上半期 FY2026 643.8＝1,432.9）計，P/S 為市值 ÷ 1,432.9（見 Val 診斷列）")
inp("tp_wA", "情境權重 A", "比率", None, 0.25, None, "Assumed", "DCF 規格第 3 節預設 25／50／25")
inp("tp_wB", "情境權重 B", "比率", None, 0.50, None, "Assumed", "同上")
inp("tp_wC", "情境權重 C", "比率", None, 0.25, None, "Assumed", "同上")
inp("cons_tp", "賣方平均目標價（17 家；2026-11-18；上半期決算後，只作對照，不進模型）", "日圓", 4250, fv("cons.tp"), 9200, "Interested-party", fsrc("cons.tp"), "只作對照，不進模型；低／高＝頁面最低／最高目標價", IV + "；賣方有維持客戶關係與評等立場的誘因")
inp("xc_cap_sh", "診斷：Capcom 流通股數（盈餘口徑交叉檢查；只作診斷）", "百萬股", None, fv("xc.capcom.sh"), None, "Verified", fsrc("xc.capcom.sh"), "只作對照，不進模型")
inp("xc_cap_px", f"診斷：Capcom 現價（{PXCAP['date']}）", "日圓", None, PXCAP["close"], None, "Verified", f"software_ai/data/px/closes_{PX.DATE}.csv 列 CAPCOM", "只作對照，不進模型")
inp("xc_cap_ni", "診斷：Capcom 歸屬淨利 TTM（Capcom 事實總帳衍生）", "¥B", None, fv("xc.capcom.ni.ttm") / 1000, None, "Derived", fsrc("xc.capcom.ni.ttm"), "只作對照，不進模型")
sec("H. 情境專屬輸入（A 樂觀＝AI 效率高、侵蝕小；B 基準；C 保守）；分化依據＝AI 工具節省的強度與 AI 供給增加造成的單價與注意力侵蝕；只作用於 Digital 分部")
SCN_RNG = {'ai_dev': {'A': (0.015, 0.05), 'B': (0.005, 0.03), 'C': (0.0, 0.015)}, 'aier': {'A': (0.0, 0.005), 'B': (0.0, 0.015), 'C': (0.005, 0.03)}, 'ai_att': {'A': (0.0, 0.005), 'B': (0.0, 0.02), 'C': (0.005, 0.04)}}   # 情境輸入的低／高：以相鄰情境值為界，最外側情境向外延伸（Assumed）
for s_, vals_ in (("ai_dev", (0.03, 0.015, 0.005)), ("aier", (0.0, 0.005, 0.015)), ("ai_att", (0.0, 0.005, 0.02))):
    for L, v in zip("ABC", vals_):
        nm = {"ai_dev": "AI 工具對 Digital 開發與內容成本的年節省率（FY2028 起，每年複利）", "aier": "AI 生成內容供給增加造成的 Digital 單價年侵蝕（FY2028 起）", "ai_att": "AI 供給增加造成注意力分流：Digital 銷售本數與網路內容年增減少（pp，FY2028 起）"}[s_]
        ev = {"ai_dev": "公司未揭露 AI 效率數字（說明資料未見生成式 AI 成本、人數或效率）；節省幅度為假設，三情境沿用遊戲樣板（Capcom）的區間",
              "aier": "AI 生成素材降低進入門檻、供給增加；侵蝕幅度無證據（Assumed）", "ai_att": "同上；注意力分流以年增減少表示，幅度無證據"}[s_]
        inp(f"{s_}_{L}", nm + f"（情境 {L}）", "比率", SCN_RNG[s_][L][0], v, SCN_RNG[s_][L][1], "Assumed", ev, "分化依據：A 樂觀（AI 效率高、供給侵蝕低）、C 保守")
SCN = [("scn_aidev", "AI 工具年節省率", "ai_dev"), ("scn_aier", "AI 供給造成單價年侵蝕", "aier"), ("scn_aiatt", "AI 供給造成注意力分流", "ai_att"), ("scn_w", "情境權重", "tp_w")]
FP = hashlib.sha256()
r = 4
for row in ROWS:
    if row[0] == "sec":
        IN.cell(r, 1, row[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, src, note, inc = row
    if key in OVR: base = OVR[key] if key != "px_date" else datetime.datetime.strptime(str(int(OVR[key])), "%Y%m%d").date()
    for c, v in enumerate((key, item, unit, lo, base, hi, tag, src, note, inc), 1):
        if v is not None: IN.cell(r, c, v)
    for c in (4, 5, 6):
        if isinstance(IN.cell(r, c).value, (int, float)): IN.cell(r, c).font = BLUE
        if isinstance(IN.cell(r, c).value, (datetime.date,)): IN.cell(r, c).number_format = "yyyy-mm-dd"
    INR[key] = r; dn(key, f"In!$E${r}")
    FP.update(f"{key}={base}".encode()); r += 1
IN_END = r
FPR = FP.hexdigest()[:12]
r += 1
IN.cell(r, 1, "情境驅動對照（純展示：D／E／F＝情境 A／B／C，只引用上方輸入列；修改請改上方藍字）").font = BOLD; SCN_SEC = r; r += 1
hdr(IN, r, ["鍵", "項目", "單位", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); SCN_H = r; r += 1
for k, nm, pre in SCN:
    ks = [f"{pre}_{L}" for L in "ABC"] if pre != "tp_w" else ["tp_wA", "tp_wB", "tp_wC"]
    IN.cell(r, 1, k); IN.cell(r, 2, nm)
    for c, kk in zip((4, 5, 6), ks): IN.cell(r, c, f"=E{INR[kk]}")
    IN.cell(r, 8, "引用 In 頁 " + "／".join(ks) + "；分化依據：A＝AI 效率高、供給侵蝕低；C 相反")
    r += 1
for c, w in zip("ABCDEFGHIJ", (14, 60, 14, 12, 12, 12, 16, 70, 60, 40)): IN.column_dimensions[c].width = w
# ================= PL（三情境）=================
YRS = list(range(2023, 2033)); FC = list(range(2027, 2033))
def cl(y): return "CDEFGHIJKL"[y - 2023]
PL["A1"] = "PL — 三情境損益（¥B；GAAP＝日本會計準則財報口徑；會計年度 3 月制，FY2027＝2026-04～2027-03）。分部＝公司五個報告分部（營收為含分部間的總額）加調整額；AI 命題只作用於 Digital 分部（家庭用遊戲本數 × 單價、網路內容與其他數位）。"
PL["A2"] = "AI 淨效果（Digital 分部利益 ¥B）＝開發與內容成本節省 −（單價侵蝕＋注意力分流損失營收）×(1−變動成本率) − 推論成本；推論成本＝開發人員 × 每人任務數 × 每任務 token × token 市價（Tokenomics 快照）。FY2027E＝上半期實績進各分部，下半期為估。分部利益＝分部利益率 × 分部營收（Digital 另加 AI 淨效果）。"
HD = 4
hdr(PL, HD, ["項目", "單位"] + [f"FY{y}{'A' if y <= 2026 else 'E'}" for y in YRS])
R = {}; cur = [HD + 1]
def nr():
    x = cur[0]; cur[0] += 1; return x
def row(s, key, label, unit, fn, hist=None, fmt="#,##0.0", bold=False):
    rr = nr(); R[s][key] = rr
    PL.cell(rr, 1, label); PL.cell(rr, 2, unit)
    if bold: PL.cell(rr, 1).font = BOLD
    for y in YRS:
        v = hist(y) if (y <= 2026 and hist) else (fn(y) if y >= 2027 and fn else None)
        if v is not None:
            c = PL[f"{cl(y)}{rr}"]; c.value = v; c.number_format = fmt
    return rr
def ref(s, key, y): return f"{cl(y)}{R[s][key]}"
SEGL = [("t", "Toys and Hobby"), ("d", "Digital"), ("v", "Visual and Music"), ("a", "Amusement"), ("o", "Other")]
def block(s):
    R[s] = {}
    PL.cell(nr(), 1, f"情境 {s}").font = BOLD
    P = lambda k, y: ref(s, k, y)
    pv = lambda k, y: ref(s, k, y - 1)
    row(s, "tt", "距 FY2027 年數", "年", lambda y: y - 2027, fmt="0")
    # --- Digital：家庭用遊戲 ---
    row(s, "hu0", "家庭用遊戲銷售本數（無注意力分流對照路徑）", "百萬本", lambda y: ("=hu_h1+hu_h2" if y == 2027 else f"={pv('hu0', y)}*(1+g_hu)"), hist=lambda y: (f"={HC('hu', y)}" if y == 2026 else None), fmt="#,##0.00")
    row(s, "hu", "家庭用遊戲銷售本數", "百萬本", lambda y: (f"={P('hu0', y)}" if y == 2027 else f"={pv('hu', y)}*(1+MAX(g_hu-ai_att_{s},-0.5))"), hist=lambda y: (f"={HC('hu', y)}" if y == 2026 else None), fmt="#,##0.00", bold=True)
    row(s, "hasp0", "家庭用遊戲平均單價（無 AI 侵蝕對照路徑）", "日圓/本", lambda y: ("=(hs_h1+hu_h2*asp_h/1000)*1000/(hu_h1+hu_h2)" if y == 2027 else f"=asp_h*(1+pi)^{P('tt', y)}"), hist=lambda y: (f"={HC('hs', y)}*1000/{HC('hu', y)}" if y == 2026 else None), fmt="#,##0")
    row(s, "eri", "AI 供給單價侵蝕累計係數 (1−aier)^年數", "倍", lambda y: f"=(1-aier_{s})^{P('tt', y)}", hist=lambda y: 1, fmt="0.000")
    row(s, "hasp", "家庭用遊戲平均單價", "日圓/本", lambda y: f"={P('hasp0', y)}*{P('eri', y)}", hist=lambda y: (f"={HC('hs', y)}*1000/{HC('hu', y)}" if y == 2026 else None), fmt="#,##0")
    row(s, "hs0", "家庭用遊戲銷售額（無 AI 侵蝕與分流對照路徑）", "¥B", lambda y: ("=hs_h1+hu_h2*asp_h/1000" if y == 2027 else f"={P('hu0', y)}*{P('hasp0', y)}/1000"), hist=lambda y: (f"={HC('hs', y)}" if y == 2026 else None))
    row(s, "hs", "家庭用遊戲（命題子列）｜Digital", "¥B", lambda y: (f"={P('hs0', y)}" if y == 2027 else f"={P('hu', y)}*{P('hasp', y)}/1000"), hist=lambda y: (f"={HC('hs', y)}" if y == 2026 else None))
    row(s, "nd0", "網路內容與其他數位（無 AI 對照路徑）", "¥B", lambda y: ("=nd_h1+((h_s_d26-h_hs26)-nd_h1py)*(1+g_nd_h2)" if y == 2027 else f"={pv('nd0', y)}*(1+g_nd)"), hist=lambda y: (f"={HC('s_d', y)}-{HC('hs', y)}" if y == 2026 else None))
    row(s, "nd", "網路內容與其他數位（命題子列）｜Digital", "¥B", lambda y: (f"={P('nd0', y)}" if y == 2027 else f"={pv('nd', y)}*(1+MAX(g_nd-ai_att_{s},-0.5))*(1-aier_{s})"), hist=lambda y: (f"={HC('s_d', y)}-{HC('hs', y)}" if y == 2026 else None))
    row(s, "r_d0", "Digital 營收（無 AI 侵蝕與注意力分流對照路徑）", "¥B", lambda y: f"={P('hs0', y)}+{P('nd0', y)}")
    row(s, "r_d", "Digital", "¥B", lambda y: f"={P('hs', y)}+{P('nd', y)}", hist=lambda y: f"={HC('s_d', y)}", bold=True)
    # --- 其他分部 ---
    row(s, "r_t", "Toys and Hobby", "¥B", lambda y: ("=s_t_h1+(h_s_t26-s_t_h1py)*(1+g_t_h2)" if y == 2027 else f"={pv('r_t', y)}*(1+g_t)"), hist=lambda y: f"={HC('s_t', y)}", bold=True)
    row(s, "r_v", "Visual and Music", "¥B", lambda y: ("=s_v_h1+(h_s_v26-s_v_h1py)*(1+g_v_h2)" if y == 2027 else f"={pv('r_v', y)}*(1+g_v)"), hist=lambda y: f"={HC('s_v', y)}", bold=True)
    row(s, "r_a", "Amusement", "¥B", lambda y: ("=s_a_h1+(h_s_a26-s_a_h1py)*(1+g_a_h2)" if y == 2027 else f"={pv('r_a', y)}*(1+g_a)"), hist=lambda y: f"={HC('s_a', y)}", bold=True)
    row(s, "r_o", "Other", "¥B", lambda y: ("=s_o_h1+(h_s_o26-s_o_h1py)*(1+g_o_h2)" if y == 2027 else f"={pv('r_o', y)}*(1+g_o)"), hist=lambda y: f"={HC('s_o', y)}", bold=True)
    segsum = lambda y: "=" + "+".join(P("r_" + k, y) for k, _ in SEGL)
    row(s, "r_sum", "分部營收合計（含分部間）", "¥B", segsum, hist=segsum)
    row(s, "r_adj", "Adjustments（分部間消除）", "¥B", lambda y: f"=-elim_r*{P('r_sum', y)}", hist=lambda y: f"={HC('s_adj', y)}", bold=True)
    row(s, "rev", "合併營收", "¥B", lambda y: f"={P('r_sum', y)}+{P('r_adj', y)}", hist=lambda y: f"={P('r_sum', y)}+{P('r_adj', y)}", bold=True)
    row(s, "chk1", "核對：分部合計 − 公司合併營收（歷史；公司揭露值四捨五入差 1–3 百萬日圓）", "¥B", None, hist=lambda y: f"={P('rev', y)}-{HC('rev', y)}", fmt="0.000")
    row(s, "chk2", "核對：命題子列合計 − 分部", "¥B", lambda y: f"=ABS({P('hs', y)}+{P('nd', y)}-{P('r_d', y)})", hist=lambda y: (f"=ABS({P('hs', y)}+{P('nd', y)}-{P('r_d', y)})" if y == 2026 else None), fmt="0.000")
    # --- Digital 成本與 AI ---
    row(s, "dev0", "Digital 開發與內容成本（無 AI 節省）＝dev_sh × 無 AI 對照營收", "¥B", lambda y: f"=dev_sh*{P('r_d0', y)}")
    row(s, "aif", "AI 節省累計係數 (1−ai_dev)^年數", "倍", lambda y: f"=(1-ai_dev_{s})^{P('tt', y)}", hist=lambda y: 1, fmt="0.000")
    row(s, "dev", "Digital 開發與內容成本（扣 AI 節省）", "¥B", lambda y: f"={P('dev0', y)}*{P('aif', y)}")
    row(s, "sav", "AI 開發成本節省（增量）", "¥B", lambda y: f"={P('dev0', y)}-{P('dev', y)}")
    row(s, "ero", "AI 供給造成的單價侵蝕與注意力分流損失營收（無 AI 對照營收 − 實際）", "¥B", lambda y: f"={P('r_d0', y)}-{P('r_d', y)}")
    row(s, "inf", "AI 推論成本（開發工具）", "¥B", lambda y: "=dev_hc*tpd*chat_tok*tok_mult*ptok/1000000*usdjpy/1000000000", fmt="#,##0.0000")
    row(s, "ain", "AI 淨效果（Digital 分部利益；節省 − 侵蝕×(1−變動成本率) − 推論成本）", "¥B", lambda y: f"={P('sav', y)}-{P('ero', y)}*(1-vc_d)-{P('inf', y)}", bold=True)
    row(s, "pf_d", "Digital 分部利益（利益率 × 無 AI 對照營收 ＋ AI 淨效果）", "¥B", lambda y: f"=md_d*{P('r_d0', y)}+{P('ain', y)}", hist=lambda y: f"={HC('pf_d', y)}")
    for k, nm in (("t", "Toys and Hobby"), ("v", "Visual and Music"), ("a", "Amusement"), ("o", "Other")):
        row(s, "pf_" + k, f"{nm} 分部利益（利益率 × 分部營收）", "¥B", lambda y, k=k: f"=md_{k}*{P('r_' + k, y)}", hist=lambda y, k=k: f"={HC('pf_' + k, y)}")
    row(s, "pf_adj", "調整額（未分攤公司費用與消除；利益）", "¥B", lambda y: f"=adj_r*{P('rev', y)}", hist=lambda y: f"={HC('pf_adj', y)}")
    row(s, "inf_r", "推論成本占 Digital 營收", "比率", lambda y: None, fmt="0.000%")
    # --- 損益表 ---
    row(s, "oi", "營業利益（分部利益加總＋調整額）", "¥B", lambda y: "=" + "+".join(P(f"pf_{k}", y) for k in ("t", "d", "v", "a", "o", "adj")), hist=lambda y: f"={HC('oi', y)}", bold=True)
    row(s, "chk3", "核對：分部利益合計＋調整額 − 公司營業利益（歷史；四捨五入差）", "¥B", None, hist=lambda y: "=" + "+".join(P(f"pf_{k}", y) for k in ("t", "d", "v", "a", "o", "adj")) + f"-{P('oi', y)}", fmt="0.000")
    row(s, "cogs", "營業成本", "¥B", lambda y: f"=(1-gm_r)*{P('rev', y)}", hist=lambda y: f"={HC('cogs', y)}")
    row(s, "gp", "毛利", "¥B", lambda y: f"={P('rev', y)}-{P('cogs', y)}", hist=lambda y: f"={P('rev', y)}-{P('cogs', y)}")
    row(s, "opx", "營業費用（毛利減營業利益；平衡項）", "¥B", lambda y: f"={P('gp', y)}-{P('oi', y)}", hist=lambda y: f"={P('gp', y)}-{HC('oi', y)}")
    row(s, "non", "營業外與特別損益淨額", "¥B", lambda y: "=nonop", hist=lambda y: f"={HC('pti', y)}-{HC('oi', y)}")
    row(s, "pti", "稅前利益", "¥B", lambda y: f"={P('oi', y)}+{P('non', y)}", hist=lambda y: f"={HC('pti', y)}")
    row(s, "tax", "所得稅（含非控制權益，微小）", "¥B", lambda y: f"={P('pti', y)}*te", hist=lambda y: f"={HC('pti', y)}-{HC('ni', y)}")
    row(s, "ni", "歸屬母公司淨利", "¥B", lambda y: f"={P('pti', y)}-{P('tax', y)}", hist=lambda y: f"={HC('ni', y)}", bold=True)
    row(s, "sh", "流通股數（年底）", "百萬股", lambda y: ("=sh_now-bb*0.5/px" if y == 2027 else f"={pv('sh', y)}-bb/(px*1.05^{P('tt', y)})"), fmt="#,##0.00")
    PL[f"F{R[s]['sh']}"] = "=sh_now"
    row(s, "eps", "EPS（日圓）", "日圓", lambda y: f"={P('ni', y)}*1000/(({pv('sh', y)}+{P('sh', y)})/2)", hist=lambda y: f"={HC('eps', y)}", fmt="#,##0.0")
    row(s, "dps", "每股股利（日圓）", "日圓", lambda y: f"=payout*{P('eps', y)}", fmt="#,##0.0")
    row(s, "div", "股利支出", "¥B", lambda y: f"={P('dps', y)}*(({pv('sh', y)}+{P('sh', y)})/2)/1000")
    fcfx = lambda y, s=s: f"(dan_r-capex_r)*{ref(s, 'rev', y)}-nwc_k*({ref(s, 'rev', y)}-{ref(s, 'rev', y - 1)})"
    row(s, "fcf", "自由現金流（淨利＋折舊攤銷 − 資本支出 − 營運資金增加）", "¥B", lambda y: f"={P('ni', y)}+{fcfx(y)}")
    row(s, "fcfd", "自由現金流扣股利", "¥B", lambda y: f"={P('fcf', y)}-{P('div', y)}", bold=True)
    row(s, "nopat", "NOPAT（EBIT − MAX(0,EBIT)×稅率；EBIT＝營業利益扣未計股票薪酬；虧損年度不認列稅盾）", "¥B", lambda y: f"=({P('oi', y)}-sbc_r*{P('rev', y)})-MAX(0,{P('oi', y)}-sbc_r*{P('rev', y)})*te")
    row(s, "fcff", "FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加）", "¥B", lambda y: f"={P('nopat', y)}+{fcfx(y)}", bold=True)
    only27 = lambda f: (lambda y: f if y == 2027 else None)
    row(s, "h2rev", "FY2027 下半期營收（評價日後；全年模型值減上半期實績）", "¥B", only27(f"={P('rev', 2027)}-h1_rev"))
    row(s, "h2oi", "FY2027 下半期營業利益（全年模型值減上半期實績）", "¥B", only27(f"={P('oi', 2027)}-h1_oi"))
    row(s, "h2nopat", "FY2027 下半期 NOPAT（EBIT − MAX(0,EBIT)×稅率）", "¥B", only27(f"=({P('h2oi', 2027)}-sbc_r*{P('h2rev', 2027)})-MAX(0,{P('h2oi', 2027)}-sbc_r*{P('h2rev', 2027)})*te"))
    row(s, "h2fcff", "FY2027 下半期 FCFF（DCF 評價日後第一欄；折舊與資本支出按下半期營收，營運資金按下半期營收對去年同期增量）", "¥B",
        only27(f"={P('h2nopat', 2027)}+(dan_r-capex_r)*{P('h2rev', 2027)}-nwc_k*({P('h2rev', 2027)}-(h_rev26-h1_rev_py))"), bold=True)
    row(s, "h2old", "對照：全年 FCFF × 評價日後年數比例（舊法口徑；不進估值）", "¥B", only27(f"={P('fcff', 2027)}*(DATE(2027,3,31)-val_date)/365"))
    for y in FC: PL[f"{cl(y)}{R[s]['inf_r']}"] = f"={P('inf', y)}/{P('r_d', y)}"; PL[f"{cl(y)}{R[s]['inf_r']}"].number_format = "0.000%"
    cur[0] += 1
for s in "ABC": block(s)
PL.cell(cur[0], 1, "標準損益表（情境 B 基準；日本會計準則，財報口徑；歷史 EPS 為基本 EPS，已按 2023-04-01 一拆三調整）").font = BOLD; cur[0] += 1
IX = {}
def isr(key, label, unit, f, fmt="#,##0.0"):
    rr = cur[0]; cur[0] += 1; IX[key] = rr; PL.cell(rr, 1, label); PL.cell(rr, 2, unit)
    for y in YRS:
        v = f(y)
        if v is not None: PL[f"{cl(y)}{rr}"] = v; PL[f"{cl(y)}{rr}"].number_format = fmt
def pb(k, y): return ref("B", k, y)
isr("rev", "營收", "¥B", lambda y: f"={pb('rev', y)}")
isr("yoy", "營收年增率（YoY）", "比率", lambda y: (f"={pb('rev', y)}/{pb('rev', y - 1)}-1" if y > 2023 else f"={pb('rev', 2023)}/{HC('rev', 2022)}-1"), "0.0%")
isr("cogs", "營業成本（COGS）", "¥B", lambda y: f"={pb('cogs', y)}")
isr("gp", "毛利", "¥B", lambda y: f"={pb('gp', y)}")
isr("gm", "毛利率", "比率", lambda y: f"={pb('gp', y)}/{pb('rev', y)}", "0.0%")
isr("opx", "營業費用", "¥B", lambda y: f"={pb('opx', y)}")
isr("oi", "營業利益", "¥B", lambda y: f"={pb('oi', y)}")
isr("opm", "營業利益率", "比率", lambda y: f"={pb('oi', y)}/{pb('rev', y)}", "0.0%")
isr("non", "其他收入（淨額；營業外與特別損益）", "¥B", lambda y: f"={pb('non', y)}")
isr("pti", "稅前利益", "¥B", lambda y: f"={pb('pti', y)}")
isr("tax", "所得稅（含非控制權益）", "¥B", lambda y: f"={pb('tax', y)}")
isr("ni", "稅後淨利（歸屬母公司）", "¥B", lambda y: f"={pb('ni', y)}")
isr("nm", "淨利率", "比率", lambda y: f"={pb('ni', y)}/{pb('rev', y)}", "0.0%")
isr("eps", "EPS（日圓；預測為完全稀釋口徑，稀釋影響約 0）", "日圓", lambda y: f"={pb('eps', y)}")
PL.cell(cur[0], 1, "比率區").font = BOLD; IX["ratio"] = cur[0]; cur[0] += 1
isr("niy", "淨利年增率", "比率", lambda y: (f"={pb('ni', y)}/{pb('ni', y - 1)}-1" if y > 2023 else f"={pb('ni', 2023)}/{HC('ni', 2022)}-1"), "0.0%")
cur[0] += 1
PL.cell(cur[0], 1, "分部加總與核對（三情境取絕對值最大者，應為 0）").font = BOLD; cur[0] += 1
CK1 = cur[0]; CK2 = cur[0] + 1; CK3 = cur[0] + 2
for rr, lab, k in ((CK1, "檢查：分部合計 − 合併營收", "chk1"), (CK2, "檢查：命題子列合計 − 分部", "chk2"), (CK3, "檢查：分部利益合計＋調整額 − 營業利益", "chk3")):
    PL.cell(rr, 1, lab); PL.cell(rr, 2, "¥B")
    for y in YRS:
        if k in ("chk1", "chk3") and y >= 2027: PL[f"{cl(y)}{rr}"] = 0
        elif k == "chk2" and y < 2026: continue
        else: PL[f"{cl(y)}{rr}"] = "=MAX(" + ",".join(f"ABS({ref(s, k, y)})" for s in "ABC") + ")"
        PL[f"{cl(y)}{rr}"].number_format = "0.000"
cur[0] += 4
PL.column_dimensions["A"].width = 66; PL.column_dimensions["B"].width = 10
for y in YRS: PL.column_dimensions[cl(y)].width = 11
# ---- CF：收支關卡 ----
CF["A1"] = "CF — 收支關卡（自由現金流扣股利，FY2027–FY2031 合計；原則第 10 節第 55、63 條）。口徑：淨利＋折舊攤銷 − 資本支出 − 營運資金增加，扣股利；庫藏股買回另列不扣。"
hdr(CF, 3, ["項目", "情境 A", "情境 B", "情境 C"])
GATE = 4
CF.cell(GATE, 1, "收支關卡（FY2027–FY2031 自由現金流扣股利合計，¥B）")
for c, s in zip((2, 3, 4), "ABC"):
    CF.cell(GATE, c, f"=SUM(PL!{cl(2027)}{R[s]['fcfd']}:{cl(2031)}{R[s]['fcfd']})").number_format = "#,##0.0"
CF.cell(GATE + 1, 1, "期間自由現金流合計（¥B）"); CF.cell(GATE + 2, 1, "期間股利合計（¥B）"); CF.cell(GATE + 3, 1, "期間庫藏股買回合計（¥B；不進關卡）")
for c, s in zip((2, 3, 4), "ABC"):
    CF.cell(GATE + 1, c, f"=SUM(PL!{cl(2027)}{R[s]['fcf']}:{cl(2031)}{R[s]['fcf']})").number_format = "#,##0.0"
    CF.cell(GATE + 2, c, f"=SUM(PL!{cl(2027)}{R[s]['div']}:{cl(2031)}{R[s]['div']})").number_format = "#,##0.0"
    CF.cell(GATE + 3, c, "=5*bb").number_format = "#,##0.0"
CF.cell(GATE + 4, 1, "關卡判定")
for c in (2, 3, 4): CF.cell(GATE + 4, c, f'=IF({"BCD"[c - 2]}{GATE}<0,"不通過","通過")')
CF.cell(GATE + 6, 1, "最低年末現金：不適用（借款僅 0.5 十億日圓；基準不模擬現金餘額，現金 cash_0 為評價日值）；期間最大單年新增舉債：無")
CF.column_dimensions["A"].width = 70
# ================= Val =================
VR = {}; vcur = [4]
VA["A1"] = "Val — 估值：DCF（FCFF，明確期到 FY2032，評價日 2026-09-30，期中折現）與 Comparable（同業 P/S 中位 × rel_mult × 目標日 TTM 營收，G6 主腿）各半；三情境依 In 頁權重加權。金額 ¥B，每股日圓。"
VA["A2"] = "目標時點＝股價基準日＋12 個月；DCF 值由評價日以股權成本推到目標時點並扣期間內除息股利；上檔空間為持有期間（現價日起 12 個月）價差，不是年化報酬。"
VA["A3"] = "三情境差異只在 AI 工具節省、在製週期、單價侵蝕與注意力分流；DCF 與 Comparable 落差分解見下方。企業價值 ≤ 0 時每股價值以企業價值下限 0 計（G9），原始讀數照列。"
hdr(VA, 4, ["項目", "情境 A／數值", "情境 B", "情境 C", "說明"]); vcur[0] = 5
def vr(key, label, b=None, c=None, d=None, fmt="#,##0.00", note=""):
    rr = vcur[0]; vcur[0] += 1; VR[key] = rr; VA.cell(rr, 1, label)
    for col, v in zip((2, 3, 4), (b, c, d)):
        if v is not None: VA.cell(rr, col, v).number_format = fmt
    if note: VA.cell(rr, 5, note)
    return rr
def v3(f, fmt="#,##0.00"): return [f(s) for s in "ABC"]
CC = lambda s: "BCD"["ABC".index(s)]
vr("rf", "無風險利率 rf", "=rf", fmt="0.00%", note=f"日本 10 年期公債 {PXR['date']}（財務省）；讀 market_params_{PX.DATE}.json")
vr("ke", "股權成本 ke＝rf＋β×ERP", "=rf+beta*erp", fmt="0.00%")
vr("wacc", "WACC（借款 0.5 十億日圓，權重全取股權；含 wacc_adj）", "=B%d+wacc_adj" % VR["ke"], fmt="0.00%", note="kd 不適用：借款 0.5 與租賃負債 16.2 十億日圓合計約占市值 0.4%，略；Beta 兩來源僅 0.13／0.14，Blume 調整後 0.42，WACC 因此偏低（見 README G3 診斷）")
vr("ronic", "RONIC（＝WACC，新投資價值中性）", "=B%d" % VR["wacc"], fmt="0.00%")
vr("stub", "評價日到 FY2027 年底（2027-03-31）的年數", "=(DATE(2027,3,31)-val_date)/365", fmt="0.000")
vr("ytp", "評價日到目標時點的年數", "=(tp_date-val_date)/365", fmt="0.000")
W_, KE, ST, YT, G = f"$B${VR['wacc']}", f"$B${VR['ke']}", f"$B${VR['stub']}", f"$B${VR['ytp']}", "g_tv"
def pvx(s):
    t = [f"PL!{ref(s, 'h2fcff', 2027)}/(1+{W_})^({ST}/2)"]
    for y in range(2028, 2033): t.append(f"PL!{ref(s, 'fcff', y)}/(1+{W_})^({ST}+{y - 2028}+0.5)")
    return "=" + "+".join(t)
vr("pvx", "明確期 FCFF 現值（評價日後到 FY2027 年底＝下半期單獨一欄，用模型下半期損益；FY2028 起整年）", *v3(pvx), fmt="#,##0.0", note="DCF 規格第 1 節：評價日後未滿一年的期間單獨一欄；下半期 FCFF＝PL 頁 h2fcff（全年模型值減上半期實績，不用全年×年數比例）；期中折現")
vr("tv", "終值 FY2033 NOPAT×(1−g÷RONIC)÷(WACC−g)", *v3(lambda s: f"=PL!{ref(s, 'nopat', 2032)}*(1+{G})*(1-{G}/$B${VR['ronic']})/({W_}-{G})"), fmt="#,##0.0")
vr("pvtv", "終值現值", *v3(lambda s: f"={CC(s)}{VR['tv']}/(1+{W_})^({ST}+5)"), fmt="#,##0.0")
vr("ev", "企業價值 EV（原始讀數）", *v3(lambda s: f"={CC(s)}{VR['pvx']}+{CC(s)}{VR['pvtv']}"), fmt="#,##0.0")
vr("evu", "企業價值（下限 0；G9）", *v3(lambda s: f"=MAX(0,{CC(s)}{VR['ev']})"), fmt="#,##0.0", note="原則第 56 條：情境 EV ≤ 0 時以 0 計；三情境原始讀數皆為正時與上列相同")
vr("tvsh", "終值占 EV", *v3(lambda s: f'=IF({CC(s)}{VR["ev"]}>0,{CC(s)}{VR["pvtv"]}/{CC(s)}{VR["ev"]},"N/M")'), fmt="0.0%", note="分母≤0 顯示 N/M")
vr("eq", "股權價值＝EV（下限 0）＋現金＋投資有價證券 − 租賃 − 借款 − 非控制權益 − 未付中間股利", *v3(lambda s: f"={CC(s)}{VR['evu']}+cash_0+sec_0-fin_lease-debt_0-mi_0-div_pay"), fmt="#,##0.0")
vr("ps0", "DCF 每股價值（評價日；÷現流通股）", *v3(lambda s: f"={CC(s)}{VR['eq']}*1000/sh_now"), fmt="#,##0")
vr("dcf", "DCF 目標價（推到目標時點、扣期間內除息股利）", *v3(lambda s: f"=MAX(0,{CC(s)}{VR['ps0']}*(1+{KE})^{YT}-(PL!{ref(s, 'dps', 2027)}-div_int)-PL!{ref(s, 'dps', 2028)}/2)"), fmt="#,##0", note="期間內除息：FY2027 期末股利（全年減中間 25）、FY2028 中間股利（以全年一半估）")
vr("pm", "Comparable 倍數：同業 P/S 中位數（七家；TTM；價格日皆 " + PXDS + "，逾期 " + str(PPG["n_stale"]) + " 家）×相對倍數 rel_mult（cm_adj）", "=ps_med*cm_adj", fmt="0.00", note="P/S 為股權口徑（不加淨現金、不扣債務；市值已只含歸屬股東部分，非控制權益不再扣）；與 PS／PSG 相對值同口徑（G6）；分部加總讀數見下方診斷區")
vr("f_ttm", "TTM 權重 f（目標時點 TTM 中 FY2028 的占比＝(目標時點−2027-03-31)÷365）", "=(tp_date-DATE(2027,3,31))/365", fmt="0.000")
vr("ttm", "目標時點 TTM 營收（FY2027E 與 FY2028E 依日數加權；目標時點＝tp_date）", *v3(lambda s: f"=(1-$B${VR['f_ttm']})*PL!{ref(s, 'rev', 2027)}+$B${VR['f_ttm']}*PL!{ref(s, 'rev', 2028)}"), fmt="#,##0.0", note="¥B；相鄰會計年度依日數加權（G7 第 4 條）")
def TTMD(s): return f"((1-$B${VR['f_ttm']})*PL!{ref(s, 'r_d', 2027)}/PL!{ref(s, 'r_sum', 2027)}+$B${VR['f_ttm']}*PL!{ref(s, 'r_d', 2028)}/PL!{ref(s, 'r_sum', 2028)})"   # Digital 占目標時點 TTM 營收比例（分部營收占分部合計；日數加權），供分部加總讀數
vr("evc", "Comparable 股權價值＝P/S 倍數×目標時點 TTM 營收（市值口徑，不扣非控制權益）", *v3(lambda s: f"=ps_med*(cm_adj*(1-{TTMD(s)})+rel_dg*{TTMD(s)})*{CC(s)}{VR['ttm']}"), fmt="#,##0.0", note="基準 rel_dg＝cm_adj：恆等於 P/S 倍數 × TTM 營收；公式內以 Digital 分部營收占比拆成兩段倍數，只供 Sens 的分部加總讀數（rel_dg＝1.00）")
vr("comp", "Comparable 目標價（股權價值 ÷ 評價日基本流通股數 sh_now；同業 P/S 也用基本股數）", *v3(lambda s: f"={CC(s)}{VR['evc']}*1000/sh_now"), fmt="#,##0")
vr("tps", "各情境加權目標價（w_dcf×DCF＋(1−w_dcf)×Comparable）", *v3(lambda s: f"=w_dcf*{CC(s)}{VR['dcf']}+(1-w_dcf)*{CC(s)}{VR['comp']}"), fmt="#,##0")
vr("wts", "情境權重 A／B／C", "=tp_wA", "=tp_wB", "=tp_wC", fmt="0%")
SP = lambda k: "=SUMPRODUCT(B%d:D%d,B%d:D%d)" % (VR[k], VR[k], VR["wts"], VR["wts"])
vr("tpdcf", "DCF 目標價（情境加權）", SP("dcf"), fmt="#,##0")
vr("tpcomp", "Comparable 目標價（情境加權）", SP("comp"), fmt="#,##0")
vr("tp", "加權目標價（DCF 與 Comparable 加權；目標時點 12 個月）", SP("tps"), fmt="#,##0")
vr("cons", "市場共識目標價（17 家平均；S&P Global 經 stockanalysis，2026-11-18）", "=cons_tp", fmt="#,##0")
vr("px", f"現價（{PXDS} 收盤）", "=px", fmt="#,##0")
vr("up", "加權目標價上檔空間（持有期間 12 個月，非年化）", "=B%d/B%d-1" % (VR["tp"], VR["px"]), fmt="0.0%")
vr("upd", "DCF 單法上檔空間", "=B%d/B%d-1" % (VR["tpdcf"], VR["px"]), fmt="0.0%")
vr("upc", "Comparable 單法上檔空間", "=B%d/B%d-1" % (VR["tpcomp"], VR["px"]), fmt="0.0%")
def recf(u): return f'IF({u}>0.5,"強力買進",IF({u}>0.25,"買進",IF({u}>=-0.25,"中立",IF({u}>=-0.5,"放空","強力放空"))))'
vr("vrate", "估值評等（只看上檔空間；> +50%、> +25%、≥ −25%、≥ −50%）", "=" + recf("B%d" % VR["up"]), fmt="@")
vr("gate", "入不敷出判定用（基準情境 B；FY2027–FY2031 自由現金流扣股利合計，¥B）", "=CF!C%d" % GATE, fmt="#,##0.0")
vr("gatej", "入不敷出判定", '=IF(B%d<0,"不通過","通過")' % VR["gate"], fmt="@")
vr("rec", "投資建議（收支不足＝入不敷出且估值評等為買進以上）", '=IF(AND(B%d<0,OR(B%d="買進",B%d="強力買進")),"收支不足",B%d)' % (VR["gate"], VR["vrate"], VR["vrate"], VR["vrate"]), fmt="@")
_SJ = json.load(open(A.sens, encoding="utf-8")) if A.sens and os.path.exists(A.sens) else {}
def _cond():
    k = _SJ.get("kreq", {}); ps = _SJ.get("rel_ps_only|高", {}).get("tp"); pg = _SJ.get("rel_psg_only|低", {}).get("tp"); r1 = _SJ.get("rel_one|高", {}).get("tp")
    if not (k and ps and pg): return ""
    g = lambda var, tag, f: ("—" if (k.get(var) or {}).get(tag) is None else f % k[var][tag])
    gp = lambda var, tag: ("—" if (k.get(var) or {}).get(tag) is None else "%.1f%%" % (100 * k[var][tag]))
    return ("成立條件（Sens 反解）：Toys and Hobby 年增 g_t（FY2028 起）需 " + gp("g_t", "px") + "（基準 3%）才使加權目標價＝現價；Toys and Hobby 分部利益率 md_t 需 " + gp("md_t", "px") + "（基準為公司 FY2027 指引）；相對倍數 cm_adj 需 " + g("cm_adj", "px", "%.3f") + "（基準為 20 季最低）。"
            "相對倍數只用 PS 讀數時加權目標價 " + f"{ps:,.0f}" + "、只用 PSG 讀數 " + f"{pg:,.0f}" + (("、相對倍數＝1.00 " + f"{r1:,.0f}") if r1 else "") + "；各讀數的評等見 Sens；基準依統一規則夾在本公司 20 季範圍內，不為評等改選讀數。")
COND = _cond()
# 並列結果：Comparable 對相對倍數為線性（rel_dg 跟隨 cm_adj），所以換一個相對倍數只要按比例縮放；欄位＝加權目標價／上檔空間／評等
for _k, _lab, _x in (("alt_ps", "並列：相對倍數只用 PS 讀數（20 季中位數）", "rm_ps"), ("alt_raw", "並列：相對倍數不夾住（geo_base 原值）", "rm_geo"), ("alt_cur", "並列：相對倍數用本公司現行值（ps_cp ÷ ps_med）", "ps_cp/ps_med")):
    vr(_k, _lab + "｜目標價｜上檔空間｜評等", "=w_dcf*B%d+(1-w_dcf)*B%d*(%s)/cm_adj" % (VR["tpdcf"], VR["tpcomp"], _x), "=B%d/B%d-1" % (vcur[0], VR["px"]), "=" + recf("C%d" % vcur[0]), fmt="#,##0", note="只作對照，不進加權目標價")
    VA.cell(VR[_k], 3).number_format = "0.0%"
vr("dist", "距最近評等邊界（百分點；<5 要揭露）", "=MIN(ABS(B%d-0.5),ABS(B%d-0.25),ABS(B%d+0.25),ABS(B%d+0.5))*100" % ((VR["up"],) * 4), fmt="0.0", note=COND)
def pvab(sc):
    t = [f"sbc_ab*PL!{ref(sc, 'h2rev', 2027)}/(1+{W_})^({ST}/2)"]
    for y in range(2028, 2033): t.append(f"sbc_ab*PL!{ref(sc, 'rev', y)}/(1+{W_})^({ST}+{y - 2028}+0.5)")
    t.append(f"sbc_ab*PL!{ref(sc, 'rev', 2032)}*(1+{G})/({W_}-{G})/(1+{W_})^({ST}+5)")
    return "=" + "+".join(t)
vr("pvab", "SBC 加回對照：股票薪酬加回的現值（FY2027 下半年到終值；sbc_ab×營收；終值為永續年金，不乘稅盾）", *v3(pvab), fmt="#,##0.00", note="只作對照，不進加權目標價；股票薪酬未找到，sbc_ab 為 Assumed 近似")
vr("dcfs", "DCF 每股目標價（股票薪酬加回；對照）", *v3(lambda s: f"=MAX(0,(({CC(s)}{VR['eq']}+{CC(s)}{VR['pvab']})*1000/sh_now)*(1+{KE})^{YT}-(PL!{ref(s, 'dps', 2027)}-div_int)-PL!{ref(s, 'dps', 2028)}/2)"), fmt="#,##0", note="同 DCF 目標價的推算方式，EV 加上加回現值")
vr("ps0s", "DCF 每股價值（股票薪酬加回；評價日；對照）", *v3(lambda s: f"=({CC(s)}{VR['eq']}+{CC(s)}{VR['pvab']})*1000/sh_now"), fmt="#,##0")
vr("tpdcfs", "DCF 目標價（股票薪酬加回；情境加權；對照，不進加權目標價）", SP("dcfs"), fmt="#,##0")
vr("sbcd", "  加回後比 DCF 目標價多（日圓）", "=B%d-B%d" % (VR["tpdcfs"], VR["tpdcf"]), fmt="#,##0.0", note="sbc_ab 為近似值，差距僅供對照")
vr("gap", "落差分解（情境 B）：DCF 目標價 − Comparable 目標價", "=C%d-C%d" % (VR["dcf"], VR["comp"]), fmt="#,##0", note="分解項皆為每股日圓、情境 B；符號約定見各列說明；核對列＝0")
vr("gap_t", "  時點與股利：DCF 由評價日推到目標時點並扣股利的增減", "=C%d-C%d" % (VR["dcf"], VR["ps0"]), fmt="#,##0")
vr("mdcf", "  DCF 隱含 P/S（DCF 股權價值 ÷ 目標時點 TTM 營收；對照，不進分解）", "=C%d/C%d" % (VR["eq"], VR["ttm"]), fmt="0.00")
VR["gap_m"] = vcur[0]; VR["gap_s"] = vcur[0] + 1; VR["gap_nc"] = vcur[0] + 2; VR["gap_rr"] = vcur[0] + 3
KP = "C%d*1000/sh_now" % VR["ttm"]
vr("gap_m", "  倍數（EV 口徑、以本公司現行 P/S 計）：(DCF 企業價值 − 現行 P/S×TTM 營收)÷股數，已加回股票薪酬；＝(EV−Comparable P/S×TTM)÷股數＋股票薪酬項＋相對倍數重估", "=(C%d-B%d*C%d)*1000/sh_now+B%d" % (VR["evu"], VR["pm"], VR["ttm"], VR["gap_s"]) + "+B%d" % VR["gap_rr"], fmt="#,##0",
   note="口徑：P/S 主腿是股權口徑，不扣股票薪酬、不加淨現金、不扣非控制權益；DCF 腿的 EV 另加淨現金（見下列）")
vr("gap_s", "  股票薪酬項：加回版 DCF 目標價 − 標準 DCF 目標價（情境 B；標準 DCF 的 NOPAT 已扣股票薪酬，P/S 主腿的同業倍數不扣；在落差中以負號計入）", "=C%d-C%d" % (VR["dcfs"], VR["dcf"]), fmt="#,##0.0", note="sbc_ab 為 Assumed 近似（區間見 In、Recon 第 5 節）；不進加權目標價")
vr("gap_nc", "  淨現金項：DCF 股權價值加淨現金（現金＋投資有價證券−租賃−借款−非控制權益−未付中間股利），P/S 主腿不加；＝淨現金÷評價日股數", "=(cash_0+sec_0-fin_lease-debt_0-mi_0-div_pay)*1000/sh_now", fmt="#,##0", note="評價日值，未乘 (1+ke)；非控制權益只在 DCF 腿扣")
vr("gap_rr", "  相對倍數重估：Comparable 由現行相對倍數（現行 P/S ÷ 同業中位）回到 rel_mult 所致的 Comparable 目標價變動（情境 B；在落差中以負號計入，即 Comparable 變低、落差變大）", "=(B%d-ps_cp)*%s" % (VR["pm"], KP), fmt="#,##0", note="＝(同業 P/S 中位×rel_mult − 本公司現行 P/S)×目標時點 TTM 營收÷股數")
vr("gap_c", "  分解核對（時點＋倍數＋淨現金−股票薪酬−相對倍數重估−落差，應為 0）", "=B%d+B%d+B%d-B%d-B%d-B%d" % (VR["gap_t"], VR["gap_m"], VR["gap_nc"], VR["gap_s"], VR["gap_rr"], VR["gap"]), fmt="0.000", note="恆等式：落差＝時點＋(EV−Comparable P/S×TTM)÷股數＋淨現金÷股數，其餘項互相抵銷")
vr("cur", f"本公司現行 P/S（{PXDS}）", "=ps_cp", fmt="0.00", note="TTM P/S；與同業 P/S 同一價格日")
vr("rel", "現行倍數 ÷ 同業 P/S 中位數（本公司現行相對值；對照 rel_mult）", "=ps_cp/ps_med", fmt="0.00", note="與 rel_mult（歷史 20 季 PS／PSG 讀數）並列")
vr("stale", "同業倍數日期（逾期標示）", f'="P/S：七家同業皆 {PXDS}（逾期 {PPG["n_stale"]} 家，{"未逾期" if PPG["n_stale"] == 0 else "有逾期，見 In 頁各家標示"}）；TTM 營收季末（共用檔）：' + "、".join(f"{n} {_qe(t)}" for n, t in (("Capcom", "CAPCOM"), ("任天堂", "NINTENDO"), ("Konami", "KONAMI"), ("Square Enix", "SQUAREENIX"), ("Koei Tecmo", "KOEITECMO"), ("Nexon", "NEXON"), ("Take-Two", "TTWO"))) + f'；本公司現行 P/S 用共用檔 TTM 營收（{OWN_QE} 季末，{OWN_TTM:,.1f} 十億日圓），2026-09-30 TTM 為 1,432.9（FY2026＋上半期 FY2027−上半期 FY2026）；對照案資料庫季末 {PPG["db_last_quarter"]["q"]}（{PPG["db_last_quarter"]["n_peers"]} 家同業有點）"', fmt="@")
vr("tv_ebit", "終值自洽檢查（DCF 規格 v1.1；只標示，不擋建置）：終端年（FY2032）營業利益是否為正（情境 A／B／C）", *v3(lambda s: f'=IF(PL!{ref(s, "oi", 2032)}>0,"是","否")'), fmt="@")
vr("tv_rank", "三情境企業價值排序與情境好壞一致（A≥B≥C）", f'=IF(AND(B{VR["ev"]}>=C{VR["ev"]},C{VR["ev"]}>=D{VR["ev"]}),"一致","不一致")', fmt="@")
vr("tv_ratio", "終端年（FY2032）FCFF÷NOPAT（情境 A／B／C；對照 1−g÷RONIC，下一列）", *v3(lambda s: f"=PL!{ref(s, 'fcff', 2032)}/PL!{ref(s, 'nopat', 2032)}"), fmt="0.000", note="本模型無延伸期：明確期最後一年與終值隱含值可不連續，為既有現象")
vr("tv_imp", "永續價值公式隱含的 FCFF÷NOPAT＝1−g÷RONIC", "=1-g_tv/B%d" % VR["ronic"], fmt="0.000")
vr("tv_flag", "終值假設是否自洽", f'=IF(AND(B{VR["tv_ebit"]}="是",C{VR["tv_ebit"]}="是",D{VR["tv_ebit"]}="是",B{VR["tv_rank"]}="一致"),"終值假設自洽（三情境終端年營業利益為正、企業價值排序與情境好壞一致）","終值假設不自洽：該情境 DCF 不作估值依據")', fmt="@")
vr("c_h", "診斷區（不進加權目標價）：相對倍數與分部加總", None, fmt="@", note="判準在算出結果前寫入 README「分部加總診斷」；本區為 Derived，只作診斷")
vr("c_mc", "本公司市值（現價 × 流通股；¥B）", "=px*sh_now/1000", fmt="#,##0.0")
vr("c_ttm", "本公司最近四季營收（2026-09-30；FY2026＋上半期 FY2027−上半期 FY2026；¥B）", "=h_rev26-h1_rev_py+h1_rev", fmt="#,##0.0", note="共用檔 peer_ps 用 " + f"{OWN_TTM:,.1f}（{OWN_QE} 季末）" + "；本列為較新口徑")
vr("c_ps9", "本公司 P/S（市值 ÷ 2026-09-30 四季營收）", "=B%d/B%d" % (VR["c_mc"], VR["c_ttm"]), fmt="0.00", note="與 In ps_cp（共用檔口徑）並列；差異來自 TTM 營收季末不同")
vr("c_ni", "本公司最近四季歸屬淨利（¥B）", "=h_ni26-h1_ni_py+h1_ni", fmt="#,##0.0")
vr("c_pe", "本公司 P/E（市值 ÷ 最近四季歸屬淨利）", "=B%d/B%d" % (VR["c_mc"], VR["c_ni"]), fmt="0.0", note="盈餘口徑，不受營業利益率差異影響")
vr("c_pec", "Capcom P/E（現價 × 流通股 ÷ TTM 歸屬淨利；只作單一對照，不是同業中位）", "=xc_cap_px*xc_cap_sh/1000/xc_cap_ni", fmt="0.0", note="Capcom 淨利取自其個股模型事實總帳；同業 P/E 其餘六家未取得（共用檔只有 P/S）")
vr("c_pr", "本公司 P/E ÷ Capcom P/E", "=B%d/B%d" % (VR["c_pe"], VR["c_pec"]), fmt="0.00", note="對照現行 P/S 相對值（Val rel）：若 P/E 相對值接近 1 而 P/S 相對值遠低於 1，折價主要來自營業利益率結構")
vr("c_opm", "本公司最近四季營業利益率（＝(FY2026−上半期 FY2026＋上半期 FY2027 營業利益) ÷ 最近四季營收）", "=(Hist!G%d-h1_oi_py+h1_oi)/B%d" % (HR["oi"], VR["c_ttm"]), fmt="0.0%", note="Capcom 最近四季營業利益率約 41%（其決算短信；v0.1.1 誤寫為約 50%）；P/S 隨利益率縮放，純遊戲同業中位 P/S 不適用於利益率較低的集團")
vr("c_dgs", "Digital 分部最近四季營收占比（分部營收 ÷ 分部合計）", "=(h_s_d26-s_d_h1py+s_d_h1)/(h_s_t26-s_t_h1py+s_t_h1+h_s_d26-s_d_h1py+s_d_h1+h_s_v26-s_v_h1py+s_v_h1+h_s_a26-s_a_h1py+s_a_h1+h_s_o26-s_o_h1py+s_o_h1)", fmt="0.0%", note="AI 命題只直接作用於此部分")
vr("c_dgp", "Digital 分部最近四季利益占分部利益合計（調整額前）", "=(h_pf_d26-pf_d_h1py+pf_d_h1)/((h_pf_t26-pf_t_h1py+pf_t_h1)+(h_pf_d26-pf_d_h1py+pf_d_h1)+(h_pf_v26-pf_v_h1py+pf_v_h1)+(h_pf_a26-pf_a_h1py+pf_a_h1)+(h_pf_o26-pf_o_h1py+pf_o_h1))", fmt="0.0%")
vr("c_dgv", "分部加總上界讀數：Digital 用遊戲同業中位 P/S（rel_dg＝1.00）× Digital 最近四季營收占市值比", "=ps_med*B%d*B%d/B%d" % (VR["c_dgs"], VR["c_ttm"], VR["c_mc"]), fmt="0.0%", note="若只 Digital 一個分部就等於市值這個比例，剩餘分部（利益占比 %s 以上）的隱含倍數會低得不合理，顯示遊戲同業 P/S 不適用於 Digital 分部的利益率" % "約 8 成")
VA.column_dimensions["A"].width = 80; VA.column_dimensions["E"].width = 80
for c in "BCD": VA.column_dimensions[c].width = 14
# ================= RevDCF =================
RV["A1"] = "RevDCF — 反向 DCF：現價隱含什麼（情境 B 路徑；FY2028–FY2032 營業利益率統一一個值，其餘不變；封閉解，FCFF 對營業利益線性）"
RV["A2"] = "把現價折回評價日得到市場隱含 EV，反解 FY2028–FY2032 統一營業利益率。反解值是「目標價＝現價」的點，不是評等門檻。"
RVR = {}
def rv(key, label, f, fmt="#,##0.00", note=""):
    rr = 4 + len(RVR); RVR[key] = rr; RV.cell(rr, 1, label); RV.cell(rr, 2, f).number_format = fmt
    if note: RV.cell(rr, 3, note)
    return rr
W = f"Val!$B${VR['wacc']}"; S_ = f"Val!$B${VR['stub']}"
def dfa(y): return f"(1+{W})^({S_}+{y - 2028}+0.5)"
rv("evreq", "市場隱含 EV（現價市值折回評價日 − 現金 − 投資有價證券＋租賃＋借款＋非控制權益＋未付中間股利）", f"=(px*sh_now/1000)/(1+Val!$B${VR['ke']})^((px_date-val_date)/365)-cash_0-sec_0+fin_lease+debt_0+mi_0+div_pay", "#,##0.0", "¥B；未扣期間股利（略高估隱含 EV 約一次股利）")
rv("c1", "每 1.00 營業利益率的現值（FY2028–FY2032＋終值）", "=" + "+".join(f"PL!{ref('B', 'rev', y)}*(1-te)/{dfa(y)}" for y in range(2028, 2033)) + f"+PL!{ref('B', 'rev', 2032)}*(1+g_tv)*(1-te)*(1-g_tv/Val!$B${VR['ronic']})/({W}-g_tv)/(1+{W})^({S_}+5)", "#,##0.0")
rv("pvoi", "模型 FY2028–FY2032 營業利益相關現值（含終值）", "=" + "+".join(f"(PL!{ref('B', 'oi', y)}-sbc_r*PL!{ref('B', 'rev', y)})*(1-te)/{dfa(y)}" for y in range(2028, 2033)) + f"+PL!{ref('B', 'nopat', 2032)}*(1+g_tv)*(1-g_tv/Val!$B${VR['ronic']})/({W}-g_tv)/(1+{W})^({S_}+5)", "#,##0.0")
rv("rest", "其餘現值（FY2027 下半年與折舊、資本支出、營運資金；情境 B 的 EV 減上列）", f"=Val!$C${VR['ev']}-B{4 + 2}", "#,##0.0")
rv("m1", "現價隱含 FY2028–FY2032 統一營業利益率", f"=(B{4}-B{4 + 3})/B{4 + 1}+sbc_r", "0.0%")
rv("m0", "模型情境 B FY2028–FY2032 營收加權營業利益率", "=(" + "+".join(f"PL!{ref('B', 'oi', y)}" for y in range(2028, 2033)) + ")/(" + "+".join(f"PL!{ref('B', 'rev', y)}" for y in range(2028, 2033)) + ")", "0.0%")
rv("gapm", "現價隱含 − 模型（百分點）", f"=(B{4 + 4}-B{4 + 5})*100", "0.0")
rv("mdc", "現價隱含 EV/EBIT（現價 EV ÷ FY2028E 營業利益，情境 B）", f"=(px*sh_now/1000-cash_0-sec_0+fin_lease+debt_0+mi_0)/PL!{ref('B', 'oi', 2028)}", "0.00", f"分子分母不同期間時序（市值 {PXDS}、營業利益 FY2028E）")
rv("sum", "摘要（公式組字）", f'="現價 "&TEXT(px,"#,##0")&" 日圓隱含 FY2028–FY2032 營業利益率約 "&TEXT(B{4 + 4},"0.0%")&"，模型情境 B 為 "&TEXT(B{4 + 5},"0.0%")&"（"&IF(B{4 + 4}>B{4 + 5},"現價要求高於模型","現價要求低於模型")&" "&TEXT(ABS(B{4 + 6}),"0.0")&" 個百分點）；FY2027 公司指引營業利益率 15.3%（Interested-party）。"', "@")# ================= Recon =================
RC["A1"] = "Recon — 對帳：公司指引、上半期實績、共識、分部與單位經濟。比較字樣由公式依數值組字。"
RCR = {}; rcur = [3]
def rch(title, cols):
    rcur[0] += 1; RC.cell(rcur[0], 1, title).font = BOLD; rcur[0] += 1; hdr(RC, rcur[0], cols); rcur[0] += 1
def rc(key, *vals, fmts=None):
    rr = rcur[0]; rcur[0] += 1; RCR[key] = rr
    for j, v in enumerate(vals, 1):
        if v is not None:
            c = RC.cell(rr, j, v)
            if fmts and j - 1 < len(fmts) and fmts[j - 1]: c.number_format = fmts[j - 1]
    return rr
BPL = lambda k, y: f"PL!{ref('B', k, y)}"
rch("1. 合併層：模型 FY2027E vs 公司指引（Interested-party）、上半期實績與共識", ["項目", "模型情境 B", "對照值", "差", "說明"])
rc("r27", "FY2027E 營收（¥B）vs 公司指引", f"={BPL('rev', 2027)}", fv("guid.rev27") / 1000, "=B{r}/C{r}-1", "指引 2026-11-10 上修（年初 1,350.0）；FY2026 年初指引 1,200 對實績 1,348（低 11%），公司指引一貫保守；v0.2 起 Toys and Hobby 下半期營收與兩大分部利益率採指引，其餘分部仍為自估", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("o27", "FY2027E 營業利益（¥B）vs 公司指引", f"={BPL('oi', 2027)}", fv("guid.oi27") / 1000, "=B{r}/C{r}-1", "FY2026 年初指引 145 對實績 189.5（低 23%）", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("m27", "FY2027E 營業利益率 vs 公司指引", f"={BPL('oi', 2027)}/{BPL('rev', 2027)}", fv("guid.oi27") / fv("guid.rev27"), "=(B{r}-C{r})*100", "差為百分點", fmts=[None, "0.0%", "0.0%", "0.0"])
rc("n27", "FY2027E 歸屬淨利（¥B）vs 公司指引", f"={BPL('ni', 2027)}", fv("guid.ni27") / 1000, "=B{r}/C{r}-1", "", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("h2r", "FY2027E 隱含下半期營收（¥B；模型全年減上半期實績）", f"={BPL('rev', 2027)}-h1_rev", "=h_rev26-h1_rev_py", "=B{r}/C{r}-1", "對照＝FY2026 下半期（全年減上半期）；差為年增率；公司指引隱含下半期 751.5（年增約 +6.7%）", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("h2o", "FY2027E 隱含下半期營業利益（¥B；模型全年減上半期實績）", f"={BPL('oi', 2027)}-h1_oi", "=Hist!G%d-h1_oi_py" % HR["oi"], "=B{r}/C{r}-1", "對照＝FY2026 下半期；公司指引隱含下半期 91.7", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("h2m", "FY2027E 隱含下半期營業利益率", "=B{p}/B{q}", "=C{p}/C{q}", "=(B{r}-C{r})*100", "對照＝FY2026 下半期；差為百分點", fmts=[None, "0.0%", "0.0%", "0.0"])
rc("c27", "FY2027E 營收 vs 賣方共識 1,480（17 家；2026-11-18，上半期決算後）", f"={BPL('rev', 2027)}", fv("cons.rev27"), "=B{r}/C{r}-1", "S&P Global 經 stockanalysis；共識與公司指引同值", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("e27", "FY2027E EPS（日圓）vs 賣方共識 260.56", f"={BPL('eps', 2027)}", fv("cons.eps27"), "=B{r}/C{r}-1", "公司指引 EPS 252.54（Interested-party）；FY2028 共識：未找到（需付費）", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
for k in ("r27", "o27", "m27", "n27", "h2r", "h2o", "h2m", "c27", "e27"):
    rr = RCR[k]
    for c in range(1, 5):
        v = RC.cell(rr, c).value
        if isinstance(v, str): RC.cell(rr, c).value = v.replace("{r}", str(rr)).replace("{p}", str(RCR["h2o"])).replace("{q}", str(RCR["h2r"]))
rch("2. 分部（官方五分部，含分部間）：FY2027 上半期實績 vs 模型 FY2027E 隱含下半期；公司 FY2027 分部指引（Interested-party）", ["分部", "上半期實績（¥B）", "上半期年增", "模型 FY2027E", "隱含下半期（¥B）", "隱含下半期年增", "FY2026 實績", "FY2026 上半期實績（¥B）", "公司 FY2027 指引（Interested-party）"])
GUIDSEG = {"t": 840.0, "d": 440.0, "v": 95.0, "a": 165.0, "o": 50.0}
for k, z in SEGL:
    rr = rc("h1" + k, z, f"=s_{k}_h1", f"=s_{k}_h1/s_{k}_h1py-1", f"=PL!{ref('B', 'r_' + k, 2027)}", None, None, f"=h_s_{k}26", f"=s_{k}_h1py", GUIDSEG[k], fmts=[None, "#,##0.0", "0.0%", "#,##0.0", "#,##0.0", "0.0%", "#,##0.0", "#,##0.0", "#,##0.0"])
    RC.cell(rr, 9).font = BLUE
    RC.cell(rr, 5, f"=D{rr}-B{rr}").number_format = "#,##0.0"
    RC.cell(rr, 6, f"=E{rr}/(G{rr}-H{rr})-1").number_format = "0.0%"
rc("h1sum", "合計（分部，含分部間）", f"=SUM(B{RCR['h1t']}:B{RCR['h1o']})", None, f"=SUM(D{RCR['h1t']}:D{RCR['h1o']})", f"=SUM(E{RCR['h1t']}:E{RCR['h1o']})", None, f"=SUM(G{RCR['h1t']}:G{RCR['h1o']})", f"=SUM(H{RCR['h1t']}:H{RCR['h1o']})", f"=SUM(I{RCR['h1t']}:I{RCR['h1o']})", fmts=[None, "#,##0.0", None, "#,##0.0", "#,##0.0", None, "#,##0.0", "#,##0.0", "#,##0.0"])
RC.cell(RCR["h1sum"], 6, f"=E{RCR['h1sum']}/(G{RCR['h1sum']}-H{RCR['h1sum']})-1").number_format = "0.0%"
rch("2b. 分部利益率：模型基準 vs FY2026 實績 vs 上半期 FY2027 vs 公司 FY2027 指引", ["分部", "模型基準", "FY2026 實績", "上半期 FY2027", "公司 FY2027 指引（Interested-party）", "說明"])
GUIDPF = {"t": 170.0, "d": 51.0, "v": 12.0, "a": 10.0, "o": 1.5}
for k, z in SEGL:
    rc("m" + k, z, f"=md_{k}", f"=h_pf_{k}26/h_s_{k}26", f"=pf_{k}_h1/s_{k}_h1", GUIDPF[k] / GUIDSEG[k], ("基準＝公司 FY2027 指引，全期持平" if k in "td" else "基準＝最近四季，全期持平（原則第 10 節第 35 條）"), fmts=[None, "0.0%", "0.0%", "0.0%", "0.0%"])
rch("3. 命題單位經濟（Digital 分部：家庭用遊戲本數、單價、網路內容與其他數位；FY2026A、FY2027E、FY2030E；情境 A／B／C）", ["項目", "情境 A", "情境 B", "情境 C", "說明"])
rc("uhu26", "FY2026A 家庭用遊戲銷售本數（百萬本）", f"=PL!{ref('B', 'hu', 2026)}", None, None, "補足資料（公司定義，不含在地化版本）", fmts=[None, "#,##0.00"])
rc("uhu27", "FY2027E 家庭用遊戲銷售本數（百萬本；含上半期實績 17.9）", *["=PL!" + ref(s, "hu", 2027) for s in "ABC"], "三情境同值：AI 效應自 FY2028 起；公司預測 37.5（Interested-party）", fmts=[None, "#,##0.00", "#,##0.00", "#,##0.00"])
rc("uhu30", "FY2030E 家庭用遊戲銷售本數（百萬本）", *["=PL!" + ref(s, "hu", 2030) for s in "ABC"], "C 情境另扣注意力分流", fmts=[None, "#,##0.00", "#,##0.00", "#,##0.00"])
rc("uasp30", "FY2030E 家庭用遊戲平均單價（日圓/本；FY2026A 4,340）", *["=PL!" + ref(s, "hasp", 2030) for s in "ABC"], "含單價侵蝕", fmts=[None, "#,##0", "#,##0", "#,##0"])
rc("urd30", "FY2030E Digital 營收（¥B）", *["=PL!" + ref(s, "r_d", 2030) for s in "ABC"], "家庭用遊戲＋網路內容與其他數位", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("usav30", "FY2030E AI 開發與內容成本節省（增量，¥B）", *["=PL!" + ref(s, "sav", 2030) for s in "ABC"], "dev_sh × 無 AI 營收 × (1−(1−ai_dev)^3)", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("uero30", "FY2030E 單價侵蝕＋注意力分流損失營收（¥B）", *["=PL!" + ref(s, "ero", 2030) for s in "ABC"], "侵蝕", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("uinf30", "FY2030E 推論成本（¥B）", *["=PL!" + ref(s, "inf", 2030) for s in "ABC"], "開發工具；占 Digital 營收約 0.01%，不重大", fmts=[None, "#,##0.0000", "#,##0.0000", "#,##0.0000"])
rc("uain30", "FY2030E AI 淨效果（Digital 分部利益，¥B）", *["=PL!" + ref(s, "ain", 2030) for s in "ABC"], "三情境分化：A＝節省大、侵蝕小；C 相反（模型輸出，非獨立證據）", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("uinfr", "FY2030E 推論成本占 Digital 營收", *["=PL!" + ref(s, "inf", 2030) + "/PL!" + ref(s, "r_d", 2030) for s in "ABC"], "推論成本占 Digital 營收", fmts=[None, "0.0000%", "0.0000%", "0.0000%"])
rc("uaishare", "FY2030E AI 淨效果占合併營業利益", *["=PL!" + ref(s, "ain", 2030) + "/PL!" + ref(s, "oi", 2030) for s in "ABC"], "AI 命題對全公司利益的直接影響上限（只作用於 Digital）", fmts=[None, "0.00%", "0.00%", "0.00%"])
rcur[0] += 1
RC.cell(rcur[0], 1, "4. 反解（整本重算）：見 Sens 頁下方「反解」區（建置時由敏感度重算寫入）"); RCR["kreq_hint"] = rcur[0]
rcur[0] += 2
rch("5. DCF（股票薪酬加回）對照：只作對照，不進加權目標價", ["項目", "情境 A", "情境 B", "情境 C", "情境加權", "說明"])
rc("sb0", "DCF 每股價值（評價日；現行）", *[f"=Val!{c}{VR['ps0']}" for c in "BCD"], None, "現行 DCF，sbc_r＝0", fmts=[None, "#,##0", "#,##0", "#,##0"])
rc("sb1", "DCF 每股價值（評價日；股票薪酬加回）", *[f"=Val!{c}{VR['ps0s']}" for c in "BCD"], None, "加回現值見 Val 頁；sbc_ab 為 Assumed 近似", fmts=[None, "#,##0", "#,##0", "#,##0"])
rc("sb2", "DCF 目標價（現行）", *[f"=Val!{c}{VR['dcf']}" for c in "BCD"], f"=Val!B{VR['tpdcf']}", "", fmts=[None, "#,##0", "#,##0", "#,##0", "#,##0"])
rc("sb3", "DCF 目標價（股票薪酬加回）", *[f"=Val!{c}{VR['dcfs']}" for c in "BCD"], f"=Val!B{VR['tpdcfs']}", "對照；不進加權目標價", fmts=[None, "#,##0", "#,##0", "#,##0", "#,##0"])
rc("sb4", "加回幅度區間（sbc_ab 低／基準／高：DCF 目標價加回的增加額，線性按 sbc_ab 比例；日圓）", f"=(Val!C{VR['dcfs']}-Val!C{VR['dcf']})*In!D{INR['sbc_ab']}/sbc_ab", f"=Val!C{VR['dcfs']}-Val!C{VR['dcf']}", f"=(Val!C{VR['dcfs']}-Val!C{VR['dcf']})*In!F{INR['sbc_ab']}/sbc_ab", None, "欄 B／C／D＝sbc_ab 低（0）／基準（0.08%）／高（0.3%）；情境 B", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("sbs", "摘要（公式組字）", f'="DCF 目標價（股票薪酬加回）"&TEXT(Val!B{VR["tpdcfs"]},"#,##0")&" 日圓，較現行 DCF "&TEXT(Val!B{VR["tpdcf"]},"#,##0")&" 日圓多 "&TEXT(Val!B{VR["sbcd"]},"#,##0.0")&" 日圓；股票薪酬未單獨揭露，加回以占營收 "&TEXT(sbc_ab,"0.00%")&" 的 Assumed 近似計（股票報酬準備金增減上界）；明確期最後一年占營收 0.08% 遠低於 15%，G13 延伸期收斂不適用；只作對照，不進加權目標價。"')
RC.column_dimensions["A"].width = 70
for c in "BCDEFGHI": RC.column_dimensions[c].width = 16
# ================= Sens =================
SENS = json.load(open(A.sens, encoding="utf-8")) if A.sens and os.path.exists(A.sens) else {}
cases = []
for row_ in ROWS:
    if row_[0] == "sec": continue
    key, item, unit, lo, base, hi = row_[:6]
    if key in ("cons_tp", "tp_wA", "tp_wB", "tp_wC", "sbc_ab", "bb") or key.startswith("scn_"): continue
    for side, v in (("低", lo), ("高", hi)):
        if isinstance(v, (int, float)) and isinstance(row_[4], (int, float, str)) and v != (base if isinstance(base, (int, float)) else None):
            cases.append((key, side, [(key, v)], item))
TTMV = lambda k: round((fv(f"segpf.{k}.fy2026") - fv(f"segpf.{k}.h126") + fv(f"segpf.{k}.h127")) / (fv(f"seg.{k}.fy2026") - fv(f"seg.{k}.h126") + fv(f"seg.{k}.h127")), 5)   # 最近四季分部利益率
TARIFF_EXCL = round((GUIDPF["t"] - fv("tariff")) / GUIDSEG["t"], 5)   # 指引利益扣除一次性退還
AIOFF = [(f"{k}_{L}", 0.0) for k in ("ai_dev", "aier", "ai_att") for L in "ABC"] + [("tpd", 0.0)]
EXTRA = [("combo_route", "低", [("ptok", blend("Luna")), ("tok_mult", tm[3])], "聯動：改走便宜模型（token 市價取低、每任務 token 取高）"),
         ("combo_pxcost", "高", [("ptok", blend("Sol")), ("tpd", 6000.0)], "聯動：token 市價高且用量高（價格與用量同向；推論成本仍不重大）"),
         ("peer_ps_db", "低", [("ps_med", PPG["db_last_quarter"]["median"])], "同業 P/S＝資料庫最近一季中位（對照，G7 第 2 條）"),
         ("rel_ps_only", "高", [("cm_adj", RM["ps_reading"])], "相對倍數只用 PS 讀數（ps_only）"),
         ("rel_psg_only", "低", [("cm_adj", RM["psg_reading"])], "相對倍數只用 PSG 讀數（psg_only）"),
         ("rel_one", "高", [("cm_adj", 1.0)], "相對倍數＝1.00（本公司與純遊戲同業同倍數；Assumed，上界讀數；全部分部同動，rel_dg 跟隨）"),
         ("md_ttm", "低", [("md_t", TTMV("t")), ("md_d", TTMV("d")), ("g_t_h2", 0.12)], "v0.1.1 的分部假設（Toys and Hobby 與 Digital 用最近四季利益率、下半期年增 12%；對照）"),
         ("combo_ai_off", "低", AIOFF, "AI 全關：無 AI 節省、無單價侵蝕與注意力分流、無推論成本（對照）"),
         ("tariff_excl", "低", [("md_t", TARIFF_EXCL)], "Toys and Hobby 利益率扣除美國關稅退還（指引利益減一次性 4.2 十億日圓，約 0.5 個百分點）"),
         ("combo_cost_dg", "高", [("dev_sh", 0.45), ("vc_d", 0.15)], "聯動：開發成本占比高（節省作用基數大）且變動成本率低（侵蝕損失全額落在利益）")]
cases += EXTRA
SE["A1"] = "Sens — 敏感度：一次改一個 In 頁輸入（敏感度低／高，整本以 LibreOffice 重算），讀加權目標價。token 市價高案只動成本一邊，標「上界」；聯動案另列。"
SE["A2"] = "豁免：cons_tp 不列：只作對照，不進模型，不影響任何目標價；sbc_ab 不列：只用於 Val 對照列，不進加權目標價；bb 不列：庫藏股買回只影響股數與 EPS，不進 DCF 與 Comparable 的每股價值。"
SE["A3"] = "讀法：相對基準＝該案加權目標價 ÷ 基準 − 1；基準檔 In 指紋與模型狀態見下方。"
rr = 5
SE.cell(rr, 1, "基準加權目標價（建置時敏感度重算）"); SE.cell(rr, 4, SENS.get("base|base", {}).get("tp")); SE_BASE = rr; rr += 1
SE.cell(rr, 1, "基準檔 In 輸入指紋（敏感度重算時）"); SE.cell(rr, 4, SENS.get("base|base", {}).get("fp", "")); SE_FPR = rr; rr += 1
SE.cell(rr, 1, "本檔 In 輸入指紋（即時）"); SE.cell(rr, 4, FPR); SE_FPC = rr; rr += 1
SE.cell(rr, 1, "模型狀態"); SE_ST = rr; rr += 1
SE.cell(rr, 1, "build_id"); SE.cell(rr, 4, BUILD_ID); SE_BID = rr; rr += 2
hdr(SE, rr, ["驅動", "設定", "方向", "加權目標價", "相對基準", "DCF 目標價", "DCF 變動（日圓）", "投資建議", "收支關卡 B", "鍵"]); SE_HDR = rr; rr += 1
SE_ROWS = []
for key, side, sets, item in cases:
    res = SENS.get(f"{key}|{side}")
    SE.cell(rr, 1, item + ("（上界：只動成本一邊）" if key == "ptok" and side == "高" else "")); SE.cell(rr, 2, "、".join(f"{k}＝{v:g}" for k, v in sets[:6]) + ("…" if len(sets) > 6 else "")); SE.cell(rr, 3, "輸入取" + side + "值")
    if res:
        SE.cell(rr, 4, res["tp"]).number_format = "#,##0"; SE.cell(rr, 5, f"=D{rr}/$D${SE_BASE}-1").number_format = "0.0%"
        SE.cell(rr, 6, res["tpdcf"]).number_format = "#,##0"; SE.cell(rr, 7, f"=F{rr}-{SENS['base|base']['tpdcf']}").number_format = "#,##0"
        SE.cell(rr, 8, res["rec"]); SE.cell(rr, 9, res["gate"]).number_format = "#,##0.0"
    SE.cell(rr, 10, "、".join(k for k, _ in sets)); SE_ROWS.append((key, side, rr, item)); rr += 1
SE_END = rr - 1
rr += 1
SE.cell(rr, 1, "加權目標價相對基準（HTML 龍捲風圖用；低案與高案）").font = BOLD; SE_T0 = rr; rr += 1
hdr(SE, rr, ["驅動（白話）", "輸入取低值", "輸入取高值"]); rr += 1
SE_T1 = rr
seen = []
for key, side, srow, item in SE_ROWS:
    if key in seen: continue
    seen.append(key)
    SE.cell(rr, 1, item[:60] + ("（上界）" if key == "ptok" else ""))
    for col, sd in ((2, "低"), (3, "高")):
        m = next((x for x in SE_ROWS if x[0] == key and x[1] == sd), None)
        if m: SE.cell(rr, col, f"=E{m[2]}").number_format = "0.0%"
    rr += 1
SE_T2 = rr - 1
rr += 1
SE.cell(rr, 1, "反解（整本重算；支持現價所需值與評等翻轉值；建置時由 sens_bandainamco.py 寫入）").font = BOLD; SE_K0 = rr; rr += 1
hdr(SE, rr, ["變數", "支持現價（目標價＝現價）所需值", "基準值", "評等升一級邊界（上檔空間 +25%，目標價＝1.25×現價）所需值", "評等降一級邊界（上檔空間 −25%，目標價＝0.75×現價）所需值"]); rr += 1
KR = SENS.get("kreq", {})
SE_KR = {}
for kk, lab in (("g_t", "Toys and Hobby 年增（FY2028 起）"), ("md_t", "Toys and Hobby 分部利益率"), ("cm_adj", "相對倍數 rel_mult")):
    SE.cell(rr, 1, lab); SE_KR[kk] = rr
    v = KR.get(kk)
    if v:
        for c, x in zip((2, 4, 5), (v.get("px"), v.get("up"), v.get("down"))):
            if x is not None: SE.cell(rr, c, x).number_format = "0.000"
    SE.cell(rr, 3, f"={kk}"); rr += 1
SE.column_dimensions["A"].width = 70
SE.cell(SE_ST, 4, f'=IF(AND(D{SE_FPR}=D{SE_FPC},ABS(Val!B{VR["tp"]}-D{SE_BASE})<0.5),"CURRENT","STALE")')# ================= README =================
def T(c, f="#,##0"): return f'TEXT({c},"{f}")'
VB = lambda k: f"Val!B{VR[k]}"
PBR = lambda k, y: f"PL!{ref('B', k, y)}"
RDR = {}; rrd = [1]
def rd(key, text, formula=True):
    r_ = rrd[0]; rrd[0] += 1; RDR[key] = r_
    RD.cell(r_, 1, ("=" + text) if formula else text); return r_
GU = lambda k: fv(k) / 1000
rd("a1", f'"萬代南夢宮（7832）個股模型 {VER}｜build_id {BUILD_ID}｜資料截止日 "&TEXT(data_date,"yyyy-mm-dd")&"｜成品日 {VDATE}｜股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"｜目標時點 "&TEXT(tp_date,"yyyy-mm-dd")&"｜本版未做先驗"')
rd("sp", '""')
rd("thesis", '"命題：AI 進入遊戲開發後，萬代南夢宮只有 Digital 分部（家庭用遊戲與網路內容，最近四季約占分部營收三成）直接面對兩個方向：開發與內容成本下降，對 AI 生成內容增加供給造成的單價與注意力侵蝕；Toys and Hobby（玩具與模型，最大利益來源）、Visual and Music、Amusement（遊樂設施）與 Other 不受模型替代，只看 IP 熱度與實體需求，模型另算。公司說明資料未見生成式 AI 的成本、人數或效率數字（未找到）。"')
rd("rec", f'"投資建議："&{VB("rec")}&"（估值評等 "&{VB("vrate")}&"；收支合計 "&{T(VB("gate"), "#,##0.0")}&" 十億日圓，"&{VB("gatej")}&"）。條件式：在 Toys and Hobby 利益率守住公司指引水準且年增放緩到基準、Digital 單價無趨勢、AI 節省依 Assumed 路徑、Comparable 取本公司 20 季最低的相對倍數（遠低於 1）的前提下成立；Toys and Hobby 需求或 IP 熱度轉弱即失效。"')
def _bnd():
    if not _SJ.get("kreq"): return ""
    nm = {k_: it_ for k_, sd_, st_, it_ in cases}
    flips = []
    for k_, sd_, st_, it_ in cases:
        r_ = _SJ.get(f"{k_}|{sd_}")
        if r_ and r_["rec"] in ("放空", "強力放空"): flips.append(f"{it_.split('（')[0][:26]}（{r_['tp']:,.0f}）")
    up_ = [f"{it_.split('（')[0][:26]}（{_SJ[f'{k_}|{sd_}']['tp']:,.0f}）" for k_, sd_, st_, it_ in cases if _SJ.get(f"{k_}|{sd_}") and _SJ[f"{k_}|{sd_}"]["rec"] in ("買進", "強力買進")]
    k = _SJ["kreq"]; pc = lambda v: "—" if v is None else "%.1f%%" % (100 * v)
    return ("單一輸入即翻轉評等的案例（Sens 整本重算，各案只動一個輸入；基準加權目標價與 −25% 邊界的距離見上，翻為放空者）：" + "；".join(flips) + "。翻為買進者（僅上界或高端讀數）：" + "；".join(up_) + "。重判觸發點（反解，加權目標價恰到 −25% 邊界）：Toys and Hobby 年增低於 " + pc((k["g_t"] or {}).get("down")) + "、利益率低於 " + pc((k["md_t"] or {}).get("down")) + "、相對倍數低於 " + ("—" if not (k["cm_adj"] or {}).get("down") else "%.3f" % k["cm_adj"]["down"]) + "（基準 " + "%.3f" % cm_base + "）。任一觸發即重判，不為維持評等而改方法。")
cm_base = min(max(RM["geo_base"], RMN), RMX)
for i, t in enumerate(("Digital 營收＝家庭用遊戲（銷售本數 × 平均單價）＋網路內容與其他數位；AI 節省作用於開發與內容成本，侵蝕作用於單價與本數、網路內容年增（自建命題，待 unit_economics 擴充）。",
                       "其他四個分部＝上半期實績＋下半期估、之後年增；分部利益＝最近四季分部利益率 × 分部營收；分部利益加調整額＝合併營業利益。",
                       "官方報告分部是 Toys and Hobby、Digital、Visual and Music（FY3/2024 以前名 IP Production）、Amusement、Other；家庭用遊戲與網路內容及其他數位為 Digital 的命題子列。",
                       "價值由 DCF 與 Comparable 各半，並看收支關卡；Comparable 用純遊戲同業 P/S 中位 × 歷史相對倍數（遠低於 1），分部加總只作診斷。"), 1):
    rd(f"p{i}", f'"{t}"')
rd("ans1", f'"Q：Digital 的單價與本數能撐住嗎？答：模型情境 B 下家庭用遊戲銷售本數 FY2026A "&{T(PBR("hu", 2026), "0.0")}&" 百萬本、FY2027E "&{T(PBR("hu", 2027), "0.0")}&"、FY2030E "&{T(PBR("hu", 2030), "0.0")}&"，平均單價 FY2026A "&{T(PBR("hasp", 2026), "#,##0")}&" → FY2030E "&{T(PBR("hasp", 2030), "#,##0")}&" 日圓/本；Digital 營收 FY2030E "&{T(PBR("r_d", 2030), "#,##0.0")}&" 十億日圓。模型輸出，非獨立證據。"')
rd("ans2", f'"Q：AI 淨效果多大？答：FY2030E 情境 A／B／C 的 AI 淨效果（Digital 分部利益）為 "&{T("PL!"+ref("A","ain",2030), "#,##0.0")}&"／"&{T("PL!"+ref("B","ain",2030), "#,##0.0")}&"／"&{T("PL!"+ref("C","ain",2030), "#,##0.0")}&" 十億日圓，占合併營業利益 "&{T("PL!"+ref("B","ain",2030)+"/PL!"+ref("B","oi",2030), "0.0%")}&"（情境 B）；推論成本僅 "&{T("PL!"+ref("B","inf",2030), "0.000")}&" 十億日圓，不重大。AI 命題對整家公司的直接影響上限受 Digital 占比限制。"')
rd("ans3", f'"Q：現價要求什麼？答："&RevDCF!B{RVR["sum"]}')
rd("o1", f'"1. 營收：FY2027E "&{T(PBR("rev", 2027), "#,##0.0")}&" 十億日圓（公司指引 1,480.0，上半期實績 728.5），FY2028E "&{T(PBR("rev", 2028), "#,##0.0")}&"，FY2030E "&{T(PBR("rev", 2030), "#,##0.0")}&"（情境 B 模型輸出）；Toys and Hobby FY2027E "&{T(PBR("r_t", 2027), "#,##0.0")}&"。"')
rd("o2", f'"2. 利益：FY2027E 營業利益 "&{T(PBR("oi", 2027), "#,##0.0")}&" 十億日圓（指引 226.0，上半期實績 134.3），營業利益率 "&{T(PBR("oi", 2027)+"/"+PBR("rev", 2027), "0.0%")}&"，FY2030E "&{T(PBR("oi", 2030)+"/"+PBR("rev", 2030), "0.0%")}&"；Toys and Hobby 分部利益占分部利益合計約七成（最近四季口徑）。"')
rd("o3", f'"3. 估值：DCF "&{T(VB("tpdcf"))}&"、Comparable "&{T(VB("tpcomp"))}&"、加權 "&{T(VB("tp"))}&" 日圓；現價 "&{T(VB("px"))}&"（"&TEXT(px_date,"yyyy-mm-dd")&"）；DCF 與 Comparable 落差 "&{T(VB("gap"))}&" 日圓，時點與倍數可完全分解。"')
rd("o4", f'"4. 收支：FY2027–FY2031 自由現金流扣股利合計 "&{T(VB("gate"), "#,##0.0")}&" 十億日圓，關卡"&{VB("gatej")}&"；借款僅 "&TEXT(debt_0,"0.0")&" 十億日圓，現金 "&{T("cash_0", "#,##0")}&" 十億日圓、投資有價證券 "&{T("sec_0", "#,##0")}&" 十億日圓。"')
rd("o5", f'"5. 成本側：Digital 開發與內容成本（假設占營收 "&{T("dev_sh", "0%")}&"）FY2030E 情境 B "&{T(PBR("dev", 2030), "#,##0.0")}&" 十億日圓，無 AI 對照 "&{T(PBR("dev0", 2030), "#,##0.0")}&"。公司未揭露開發成本與人數；AI 節省幅度為 Assumed。"')
rd("bnd", '"評等邊界說明：加權目標價 "&TEXT(' + VB("tp") + ',"#,##0")&" 日圓，上檔 "&TEXT(' + VB("up") + ',"+0.0%;-0.0%")&"，距最近評等邊界 "&TEXT(' + VB("dist") + ',"0.0")&" 個百分點（跌破 −25% 即放空）。' + _bnd().replace('"', '""') + '"')
rd("hero", f'"加權目標價 "&{T(VB("tp"))}&" 日圓，上檔空間 "&{T(VB("up"), "+0.0%;-0.0%")}&"（現價 "&{T(VB("px"))}&"，"&TEXT(px_date,"yyyy-mm-dd")&" 收盤）；DCF "&{T(VB("tpdcf"))}&"、Comparable "&{T(VB("tpcomp"))}&"。兩大分部利益率採公司指引；相對倍數取本公司 20 季最低 "&TEXT(cm_adj,"0.00")&"（現行 "&TEXT(ps_cp/ps_med,"0.00")&"），Beta 借同業中位，兩項最脆弱：只用 PS 讀數時 "&TEXT({VB("alt_ps")},"#,##0")&" 日圓、評等"&{"Val!$D$" + str(VR["alt_ps"])}&"，所以這個評等還不能當成確定的判斷。"')
rd("diag", f'"發布前合理性診斷（G3）：DCF 目標價 ÷ 現價 "&{T(VB("tpdcf")+"/"+VB("px"), "0.00")}&" 倍（"&IF(AND({VB("tpdcf")}/{VB("px")}>=0.25,{VB("tpdcf")}/{VB("px")}<=4),"在 0.25–4 倍內","超出 0.25–4 倍，須診斷")&"）；EV "&IF(Val!C{VR["ev"]}>0,"為正","為負")&"；評等 "&{VB("vrate")}&IF(OR({VB("vrate")}="強力買進",{VB("vrate")}="強力放空"),"，須診斷","，非強力評等")&"；FY2027E 營收較公司指引 "&TEXT({PBR("rev", 2027)}/{GU("guid.rev27")}-1,"+0.0%;-0.0%")&"、營業利益較指引 "&TEXT({PBR("oi", 2027)}/{GU("guid.oi27")}-1,"+0.0%;-0.0%")&"（門檻 10%："&IF(OR(ABS({PBR("rev", 2027)}/{GU("guid.rev27")}-1)>0.1,ABS({PBR("oi", 2027)}/{GU("guid.oi27")}-1)>0.1),"超出，須診斷","未超出")&"；公司指引 FY2026 年初對實績低 11%／23%，指引一貫保守）。診斷結論：Comparable（P/S 主腿）"&{T(VB("tpcomp"))}&" 日圓，DCF "&{T(VB("tpdcf"))}&" 日圓，落差 "&{T(VB("gap"))}&" 日圓；Comparable P/S "&{T(VB("pm"), "0.00")}&" 倍（同業中位 "&TEXT(ps_med,"0.00")&" × rel_mult "&TEXT(cm_adj,"0.00")&"）、DCF 隱含 P/S "&{T(VB("mdcf"), "0.00")}&" 倍，WACC "&TEXT({VB("wacc")},"0.0%")&"（日圓名目 rf "&TEXT(rf,"0.00%")&" 加同業中位 Blume 調整後 Beta "&TEXT(beta,"0.00")&"；本公司原始 Beta 兩來源只有 "&TEXT(beta_sa,"0.00")&"、"&TEXT(beta_yf,"0.00")&"）、終值占 EV "&TEXT(Val!C{VR["tvsh"]},"0%")&"（未達 80% 標示門檻）。DCF 仍受低折現率支撐，Comparable 偏低來自相對倍數；兩法落差屬估值方法間的判斷，非建模錯誤，Sens 有 Beta 與 WACC 案。"')
rd("dist", f'IF({VB("dist")}<5,"評等距最近邊界僅 "&{T(VB("dist"), "0.0")}&" 個百分點（加權目標價再 "&TEXT(IF({VB("up")}<0,0.75*{VB("px")},1.25*{VB("px")})-{VB("tp")},"+#,##0;-#,##0")&" 日圓即翻轉評等）。{COND}","評等距最近邊界 "&{T(VB("dist"), "0.0")}&" 個百分點。{COND}")')
rd("drv", f'"驅動：Digital 營收＝家庭用遊戲（本數×單價；單價隨 IP 定價權與 AI 侵蝕，本數隨注意力分流）＋網路內容與其他數位；其他四分部＝上半期實績＋下半期估，之後年增；分部營收合計加調整額（分部間消除）＝合併營收（核對列歷史差 1–3 百萬日圓為公司揭露值四捨五入）。分部利益＝分部利益率×營收（Digital 另加 AI 淨效果）；分部利益加調整額＝營業利益；營業成本與營業費用只是拆分，不影響營業利益。"')
rd("ver", f'"{VER}（{VDATE}，全市場稽核修正）：Toys and Hobby 與 Digital 的分部利益率、Toys and Hobby 下半期年增改採公司 2026-11-10 指引；相對倍數夾在本公司 20 季範圍內（取最低）；Beta 改借同業中位；Comparable 不再扣非控制權益。v0.1.1（2026-12-23）：現金扣除擔保 0.639、租賃負債補流動部分（12.125 → 16.194）、補列借款 0.478（十億日圓，有價證券報告書）；補股利政策；rf 逾期天數改為隨日期計算；情境輸入補區間；預測不變。前一版 v0.1（2026-12-07，G16 第三批新建）：首版。市場輸入全部在建置時讀共用資料檔（現價 {PXDS} 收盤 "&TEXT(px,"#,##0")&" 日圓、rf 日本 10 年期 "&TEXT(rf,"0.000%")&"、同業 P/S 七家皆 {PXDS} 價格日、歷史相對倍數方法 v2 geo_base "&TEXT(rm_geo,"0.00")&"）；財報實績最近一期＝FY3/2027 第 2 季（2026-09-30，決算短信 2026-11-10）；Tokenomics 快照 v22.5。終值折現年數：與樣板同一慣例（評價日後第一欄長度＋5 年；已量測與評價日到 FY2032 年底的年數只差約 0.006 年），不修改。本版未做先驗；未做 Meta 的算力、自用 AI 讀法 2、Wattonomics、三層協調（不適用：非算力公司、非 Siliconomics 覆蓋）。"')
rd("rm1", f'"相對倍數與 Comparable 口徑（G6）：rel_mult＝"&TEXT(cm_adj,"0.00")&"（PS 與 PSG 兩讀數幾何平均為 "&TEXT(rm_geo,"0.00")&"，低於本公司 20 季最低 "&TEXT(rm_min,"0.00")&"，依統一規則夾到最低；來源 relmult_hist/out/bandainamco.json，Derived）。Comparable 主腿：七家純遊戲同業 P/S 中位 "&TEXT(ps_med,"0.00")&"（"&TEXT(px_date,"yyyy-mm-dd")&" 價格日；對照案資料庫季末中位 "&TEXT(ps_db,"0.00")&"）× rel_mult "&TEXT(cm_adj,"0.00")&" ＝ "&TEXT({VB("pm")},"0.00")&" 倍，乘目標時點 TTM 營收（FY2027E 與 FY2028E 依日數加權）後 ÷ 評價日基本流通股數。本公司現行 P/S "&TEXT(ps_cp,"0.00")&"（共用檔 TTM 營收季末 {OWN_QE}；以 2026-09-30 四季營收計 "&TEXT(Val!B{VR["c_ps9"]},"0.00")&"），為同業中位的 "&TEXT(ps_cp/ps_med,"0.00")&" 倍。Sens 另列同業 P/S＝資料庫最近一季中位案、ps_only "&TEXT(rm_ps,"0.00")&"、psg_only "&TEXT(rm_psg,"0.00")&"、未夾住的 geo_base、20 季最高、相對倍數＝1.00。"')
rd("rm2", f'IF(rm_div>0.3,"PS 與 PSG 兩讀數差異大（分歧度 "&TEXT(rm_div,"0%")&"，超過 30%）：PS 讀數 "&TEXT(rm_ps,"0.00")&"、PSG 讀數 "&TEXT(rm_psg,"0.00")&"。原因是成長比：本公司 TTM 營收年增 "&TEXT(rm_gco,"0.0%")&"，同業中位 "&TEXT(rm_gpe,"0.0%")&"（relmult_hist 方法 v2：取同業有值達門檻的最近季 {RM["growth_ratio"]["quarter"]}，{RM["growth_ratio"]["n_peers"]} 家同業有值、門檻 {RM["growth_ratio"]["threshold"]}），成長比 "&TEXT(rm_gr,"0.00")&"；PSG 讀數＝PSG 相對值中位數 "&TEXT(rm_psgm,"0.00")&" × 成長比 "&TEXT(rm_gr,"0.00")&" ≈ "&TEXT(rm_psgm*rm_gr,"0.00")&"。PS 讀數不計成長差；本公司成長（{RM["growth_ratio"]["quarter"]} 季末 TTM）低於同業中位，PSG 讀數因此低於 PS 讀數（本公司上半期 FY2027 營收已加速到 +13%，該季尚未反映）。兩者幾何平均 "&TEXT(rm_geo,"0.00")&" 低於 PS 序列 {RM["ps_stats"]["n"]} 季的最低 "&TEXT(rm_min,"0.00")&"（區間上緣 "&TEXT(rm_max,"0.00")&"），等於假設市場給出過去五年從沒給過的折價，因此夾到 "&TEXT(cm_adj,"0.00")&"。並列結果：只用 PS 讀數 "&TEXT(Val!B{VR["alt_ps"]},"#,##0")&" 日圓（"&Val!D{VR["alt_ps"]}&"）、不夾住 "&TEXT(Val!B{VR["alt_raw"]},"#,##0")&" 日圓（"&Val!D{VR["alt_raw"]}&"）、用現行相對值 "&TEXT(Val!B{VR["alt_cur"]},"#,##0")&" 日圓（"&Val!D{VR["alt_cur"]}&"）。","PS 與 PSG 兩讀數分歧度 "&TEXT(rm_div,"0%")&"，未超過 30%。")')
rd("sotp", f'"分部加總診斷（判準在看結果前寫定，全文見資料夾 README）：本公司相對倍數遠低於 1，原因不是分部組合而是利益率結構（證據只有 Capcom 單一 P/E 對照，不強）。現行 P/S "&TEXT(Val!B{VR["c_ps9"]},"0.00")&"（2026-09-30 四季營收口徑）為同業中位的 "&TEXT(Val!B{VR["c_ps9"]}/ps_med,"0.00")&" 倍，但 P/E "&TEXT(Val!B{VR["c_pe"]},"0.0")&" 約為 Capcom（"&TEXT(Val!B{VR["c_pec"]},"0.0")&"）的 "&TEXT(Val!B{VR["c_pr"]},"0.00")&" 倍；最近四季營業利益率 "&TEXT(Val!B{VR["c_opm"]},"0.0%")&"，遠低於純遊戲同業（Capcom 約 41%）。Digital 占分部營收 "&TEXT(Val!B{VR["c_dgs"]},"0%")&"、占分部利益 "&TEXT(Val!B{VR["c_dgp"]},"0%")&"；若 Digital 用遊戲同業中位 P/S（rel_dg＝1.00），Digital 一個分部就相當於現價市值的 "&TEXT(Val!B{VR["c_dgv"]},"0%")&"，剩下的 Toys and Hobby 等分部（利益占約 "&TEXT(1-Val!B{VR["c_dgp"]},"0%")&"）隱含倍數不合理。其餘四分部在共用資料檔沒有任何同業，所以分部 P/S 加總取不到「更合理」的證據：不採用，主腿維持全公司 P/S × 歷史 rel_mult；分部加總只列 Sens（rel_dg＝1.00 讀數）。Sens 另有相對倍數＝1.00 讀數（上界，Assumed，與上述 P/E 交叉檢查矛盾，不作估值依據）。"')
rd("sp2", '""')
rd("h_md", '"市場資料日期"', formula=True)
_QLIST = "、".join(sorted({_qe(t) for t in ("CAPCOM", "NINTENDO", "KONAMI", "SQUAREENIX", "KOEITECMO", "NEXON", "TTWO")}))
_QNOTE = "、".join(n for n, t in (("Konami", "KONAMI"), ("Nexon", "NEXON"), ("Take-Two", "TTWO")) if _qx(t)) + ("的季末為共用檔標註的推定或沿用值，" if any(_qx(t) for t in ("KONAMI", "NEXON", "TTWO")) else "")
rd("md1", f'"現價 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤，經 px.py）；rf {PXR["date"]}（較現價日早 "&(NETWORKDAYS(DATE({PXR["date"][:4]},{int(PXR["date"][5:7])},{int(PXR["date"][8:])}),px_date)-1)&" 個營業日，"&IF(NETWORKDAYS(DATE({PXR["date"][:4]},{int(PXR["date"][5:7])},{int(PXR["date"][8:])}),px_date)-1>2,"逾 2 個營業日門檻，標示逾期；十年期日圓公債殖利率日變動幅度未查，WACC ±1 個百分點案涵蓋","未逾期")&"）；同業 P/S：七家皆 {PXDS}（逾期 {PPG["n_stale"]} 家），TTM 營收季末（共用檔）：{_QLIST}（{_QNOTE}見資料夾 README 限制）；USD/JPY {PXF["date"]}（只換算推論成本）；共識目標價 2026-11-18（上半期決算後）。"')
rd("h_fail", '"主要失效條件"', formula=True)
rd("f1", '"Toys and Hobby 分部營收年增與分部利益率轉弱（觀察：每季決算短信分部表；上半期 FY2027 營收 +29.6%、利益率 24.5%，FY2026 全年 18.8%）。"')
rd("f2", '"IP 銷售高位無法延續（觀察：說明資料的 Gundam、ONE PIECE、DRAGON BALL 集團 IP 銷售；上半期 Gundam 1,223 億日圓，去年同期 1,272 億）。"')
rd("f3", '"Digital 單價與本數趨勢轉為下降，或 AI 效率沒有降低 Digital 分部成本率（觀察：家庭用遊戲每本單價、Digital 分部利益率；FY2026 11.9%、上半期 FY2027 12.8%）。"')
rd("h_risk", '"風險登錄"', formula=True)
RISK_HDR = rrd[0]
RISKS = (("風險", "是否建模", "理由", "觀察指標"),
         ("IP 集中（Gundam、ONE PIECE、DRAGON BALL 集團 IP 銷售上半期合計約 2,711 億日圓，與分部營收口徑不同、不可相加）", "是（g_t、md_t 區間）", "Toys and Hobby 成長與利益率有區間；IP 週期為事件", "說明資料 IP 別銷售"),
         ("匯率（日圓兌美元、歐元；家庭用遊戲本數約 91% 在美洲與歐洲）", "否（單價區間 pi 涵蓋）", "公司未揭露匯率假設（未找到）、TTM 平均匯率未找到；營收匯率傳導未建模", "USD/JPY 與每本單價"),
         ("美國關稅與一次性退還（上半期 Toys and Hobby 利益含退還約 42 億日圓）", "是（Sens：tariff_excl）", "一次性，已列對照案", "說明資料關稅項"),
         ("生成式 AI 供給與平台政策", "是（單價侵蝕、注意力分流）", "公司未揭露 AI 數字；外部供給增加無證據", "每本單價與 Digital 利益率"),
         ("非營業權益投資（投資有價證券 179 十億日圓，約占市值 4%）", "是（Sens：sec_0 低案＝0）", "帳面不等於可變現價值", "有價證券報告書的個別投資明細（尚未逐檔核）"),
         ("本公司原始 Beta 極低（0.13–0.14），改借同業中位", "是（Sens：beta、WACC）", "用本公司 Beta 會把 WACC 壓到 4.8%；用同業中位是借來的假設", "Beta 來源更新、同業 Beta 中位"),
         ("海外工作室收攤（Reflector Entertainment，2026-11 公告，報導的特別損失約 35 億日圓）", "否", "未找到公司說明是否已含在 FY2027 指引內；一次性，不影響終值", "第 3 季決算的特別損失"))
for t in RISKS:
    r_ = rrd[0]; rrd[0] += 1
    for c, v in enumerate(t, 1): RD.cell(r_, c, v)
rd("sp3", '""')
rd("h_load", '"承重最大的 Assumed／Analogy 與可證偽指標"', formula=True)
rd("l1", '"Toys and Hobby 利益率 md_t（公司指引 20.2%，區間 17–24%）與年增 g_t／g_t_h2：分部利益占約七成；可證偽：FY2027 第 3、4 季決算短信分部表。"')
rd("l2", '"Digital 家庭用遊戲單價與本數（pi、g_hu、hu_h2）：混合效應大、無趨勢；可證偽：每季家庭用遊戲每本單價與銷售本數（補足資料）。"')
_psonly = next(r_ for k_, sd_, r_, _ in SE_ROWS if k_ == "rel_ps_only")
rd("l3", f'"相對倍數 rel_mult（cm_adj，基準夾在 20 季最低，區間為未夾住值到 20 季最高）：兩讀數分歧大（成長比）；主腿為 P/S 口徑；可證偽：本公司現行 P/S 相對值（Val 頁 rel）持續高於或低於 rel_mult。這是本模型最脆弱的判斷（relmult_hist 方法 v2）：rel_mult 只用 PS 讀數時加權目標價（Sens）約 "&TEXT(Sens!D{_psonly},"#,##0")&" 日圓、評等 "&Sens!H{_psonly}&"（基準 "&TEXT(Val!B{VR["tp"]},"#,##0")&"）；PSG 有效點 {RM["psg_stats"]["n"]} 季；成長比取 {RM["growth_ratio"]["quarter"]}（{RM["growth_ratio"]["n_peers"]} 家同業有值，門檻 {RM["growth_ratio"]["threshold"]}），仍是單季讀數。"')
rd("l4", '"AI 效率（ai_dev，A／B／C 3%／1.5%／0.5%）與開發成本占比（dev_sh）：公司未揭露；可證偽：Digital 分部利益率與成本率逐年變化（FY2026 11.9%）。對全公司直接影響上限小。"')
rd("sp4", '""')
rd("h_na", '"不適用說明"', formula=True)
rd("na1", '"不適用：Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics 對照：萬代南夢宮不自建 AI 算力，AI 成本以向模型商購買的 token 計（開發工具）。"')
rd("na2", '"不適用：三層協調（Coord 頁、對帳中旗標、兩讀數）：非 Siliconomics 覆蓋。"')
rd("na3", '"股數：公司稱無稀釋股（FY3/2026 稀釋 EPS 以「－」表示），股票報酬準備金 1.4 十億日圓，以流通股數為準；ASR、可轉債：未見。淨債務：借款 0.478 與租賃負債 16.194 十億日圓取 2026-03-31 有價證券報告書附屬明細表（2026-09-30 決算短信不單列）；現金已扣提供擔保的 0.639 十億日圓；營業租賃不另計。股票薪酬占營收 ≤0.08%，遠低於 15%，G13 延伸期收斂不適用（模型無延伸期，明確期到 FY2032）。"')
rd("na4", '"本版未做先驗。"')
rd("unit", '"本次產業的單位經濟原型（遊戲，多分部）：營收恆等式＝Digital：家庭用遊戲銷售本數 × 平均單價＋網路內容與其他數位；其他分部：營收 × 利益率。AI 增量＝開發與內容成本節省（只作用於 Digital）；AI 侵蝕＝單價與注意力分流；推論成本＝開發工具用量。變數待 unit_economics 擴充；詳見 repo README。"')
rd("nf", '"未找到／未查：FY2022–FY2025 家庭用遊戲銷售本數與子類別銷售額（補足資料欄位標籤在轉錄中遺失，分不出來）；網路內容與家庭用遊戲 FY2026 全年值只有補足資料單源；Digital 分部人員數與開發成本；AI 營收、AI 專案成本與推論成本；股票薪酬；匯率假設與 TTM 平均匯率；2026-09-30 的租賃負債、借款與擔保現金（沿用 2026-03-31 值）；EPS 共識 FY2028；盈餘型同業倍數（只取得 Capcom 單一對照）；Q&A 與說明會對 AI 的說法（未讀）；investing.com Beta（頁面抓取失敗）。"')
rd("sp5", '""')
rd("h_ws", '"工作表：README、In、Hist、PL、CF、Val、Recon、RevDCF、Sens、Sources"', formula=True)
RD.column_dimensions["A"].width = 160; RD.column_dimensions["B"].width = 16; RD.column_dimensions["C"].width = 50; RD.column_dimensions["D"].width = 40
# ================= Sources =================
SO["A1"] = "Sources — 來源與版本"
SO["A2"] = "Tokenomics 快照"; SO["B2"] = f"{TKV}（{TK['source']['file']}；commit {TK['source']['commit'][:8]}；擷取 {TK['source']['extractedAt']}；names：data/tk_names.txt；重現檢查 import_tokenomics.py --check）"
SO["A3"] = "事實總帳"; SO["B3"] = f"data/facts_bandainamco.csv／json（{len(FJ)} 列）；研究包 data/research_bandainamco.md"
SO["A4"] = "公開資料局限"; SO["B4"] = "決算短信、補足資料、說明資料經 WebFetch 摘要模型轉錄，PDF 原文未逐字人工核對；補足資料的子類別表列標籤在轉錄中遺失，只用與轉載（gamebusiness.jp）互核成立者；資料商只作第二來源。"
dn("tk_version_note", "Sources!$B$2")
# ================= 輸出 =================
def split_lits(f, mx=240):
    def rp(m):
        s = m.group(1)
        if len(s) <= mx: return m.group(0)
        parts = [s[i:i + mx] for i in range(0, len(s), mx)]
        # 避免把雙引號跳脫（""）切開
        out = []
        for p_ in parts:
            out.append('"' + p_ + '"')
        return "&".join(out)
    return re.sub(r'"((?:[^"]|"")*)"', rp, f)
for ws in wb.worksheets:
    ws.sheet_view.zoomScale = 90
    for row_ in ws.iter_rows():
        for c in row_:
            if isinstance(c.value, str) and c.value.startswith("=") and len(c.value) > 255: c.value = split_lits(c.value)
wb.save(A.out)
rm = {"R": R, "IX": IX, "VR": VR, "RVR": RVR, "RCR": RCR, "RDR": RDR, "GATE": GATE, "CK1": CK1, "CK2": CK2, "CK3": CK3, "INR": INR, "SCN_H": SCN_H, "HD": HD,
      "SE": {"BASE": SE_BASE, "ST": SE_ST, "BID": SE_BID, "HDR": SE_HDR, "END": SE_END, "T0": SE_T0, "T1": SE_T1, "T2": SE_T2, "K0": SE_K0, "KR": SE_KR, "FPR": SE_FPR},
      "SE_ROWS": SE_ROWS, "CASES": [(k, sd, st) for k, sd, st, _ in cases], "RISK_HDR": RISK_HDR, "HR": HR, "BUILD_ID": BUILD_ID, "FPR": FPR, "IN_END": IN_END, "SCN_SEC": SCN_SEC}
json.dump(rm, open(os.environ.get("ROWMAP", os.path.join(HERE, "data", "rowmap.json")), "w", encoding="utf-8"), ensure_ascii=False)
print("saved", A.out, BUILD_ID)