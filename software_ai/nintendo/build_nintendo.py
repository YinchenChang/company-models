# 任天堂（東證 7974）個股模型 v0.1（遊戲次產業，複製 Capcom 樣板；任天堂為硬體＋軟體平台：Switch 2 世代循環是首要承重變數，AI 命題〔開發成本、內容供給〕為次要變數）
# 用法：python3 build_nintendo.py raw.xlsx [--sens sens.json] [--set 鍵=值 ...]；再以 LibreOffice 重算（make_v01.sh）。
# 金額：十億日圓（¥B）；硬體台數、軟體本數：百萬；股數：百萬股；每股單價：日圓；硬體單價：千日圓。FY＝3 月制，以結束年標示（FY2027＝2026-04～2027-03）。評價日 2026-09-30（最近可得資產負債表）。
# 本版未做先驗（工作單 G 節）。Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics、三層協調：不適用（見 README）。
# 命題模組（硬體台數 × 單價；軟體本數 × 每本營收；世代循環）為自建，標「待 unit_economics 擴充」。
import sys, os, re, json, argparse, hashlib, datetime, importlib.util
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
HERE = os.path.dirname(os.path.abspath(__file__))
ap = argparse.ArgumentParser(); ap.add_argument("out"); ap.add_argument("--sens"); ap.add_argument("--set", action="append", default=[])
A = ap.parse_args()
_pxp = os.path.join(HERE, "..", "data", "tools", "px.py")
_pxs = importlib.util.spec_from_file_location("swai_px", _pxp); PX = importlib.util.module_from_spec(_pxs); _pxs.loader.exec_module(PX)
PXC = PX.close("NINTENDO"); PXR = PX.rf("JP")          # 全批統一市場輸入（G14）；不寫死。匯率 fx／fx_ref 為公司半期平均假設，不讀即期資料
PXDS = PXC["date"]; PXDD = datetime.date.fromisoformat(PXDS)
OVR = {k: float(v) for k, v in (s.split("=", 1) for s in A.set)}   # px_date 以 YYYYMMDD 指定（拆解表的舊日期案）
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
VER = "v0.3"; VDATE = "2026-12-29"
TKF = "data/tokenomics_snapshot_v22.6.json"
def _bid():
    h = hashlib.sha256()
    for fn in ["build_nintendo.py", "data/facts_nintendo.json", TKF, "../data/relmult_hist/out/nintendo.json", f"../data/relmult_hist/out/peer_ps_{PX.DATE}_nintendo.json", "../data/tools/px.py", os.path.relpath(PX.CLOSES_FILE, HERE), os.path.relpath(PX.PARAMS_FILE, HERE)]:
        h.update(fn.encode()); h.update(open(os.path.join(HERE, fn), "rb").read())
    return f"nintendo-{VER}-{h.hexdigest()[:10]}"
BUILD_ID = _bid()
FJ = {x["id"]: x for x in json.load(open(os.path.join(HERE, "data/facts_nintendo.json"), encoding="utf-8"))}
TK = json.load(open(os.path.join(HERE, TKF), encoding="utf-8"))
RM = json.load(open(os.path.join(HERE, "../data/relmult_hist/out/nintendo.json"), encoding="utf-8"))["groups"]["all"]; RMS = RM["sens"]
PPF = f"peer_ps_{PX.DATE}_nintendo.json"
PP = json.load(open(os.path.join(HERE, "../data/relmult_hist/out", PPF), encoding="utf-8"))["companies"]["nintendo"]; PPG = PP["groups"]["all"]; PPP = PPG["peers"]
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
HI["A1"] = "Hist — 歷史財務（金額 ¥B、台數與本數 百萬、單價 日圓；公式只引用本頁；來源與標記見各列）。FY2022–FY2026（結束年；3 月制）＝C–G 欄。公司只有單一應報導部門；營收類別取決算說明資料的銷售類別，硬體／軟體由「硬體占比」推得（Derived）。"
hdr(HI, 3, ["項目", "單位", "FY2022", "FY2023", "FY2024", "FY2025", "FY2026", "標記", "來源"])
HR = {}
def hrow(key, label, unit, vals, tag, src, scale=1.0, nd=6):
    rr = 4 + len(HR); HR[key] = rr
    HI.cell(rr, 1, label); HI.cell(rr, 2, unit)
    for j, v in enumerate(vals):
        if v is not None: HI.cell(rr, 3 + j, round(v / scale, nd)).font = BLUE
    HI.cell(rr, 8, tag); HI.cell(rr, 9, src)
def hrowf(key, label, unit, fn, tag, src, ys=range(2022, 2027)):
    rr = 4 + len(HR); HR[key] = rr
    HI.cell(rr, 1, label); HI.cell(rr, 2, unit)
    for y in ys:
        v = fn(y)
        if v is not None: HI.cell(rr, 3 + y - 2022, v)
    HI.cell(rr, 8, tag); HI.cell(rr, 9, src)
Y5 = range(2022, 2027)
def fl(pat, ys=Y5): return [FJ.get(pat.format(y), {}).get("value") for y in ys]
def HCx(key, y): return f"{'CDEFG'[y - 2022]}{HR[key]}"
SRC_IS = "決算短信 FY3/2026、FY3/2024、FY3/2023 與 Annual Report 2026 p.3（五年摘要）"
hrow("rev", "合併營收", "¥B", fl("rev.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("cogs", "營業成本", "¥B", fl("cogs.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("sga", "銷管費（含研發費、廣告費）", "¥B", fl("sga.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("oi", "營業利益", "¥B", fl("oi.fy{}"), "Verified", "Annual Report 2026 p.3；決算短信", 1000.0)
hrow("ord", "經常利益", "¥B", fl("ord.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("pti", "稅前利益", "¥B", fl("pti.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("ni", "歸屬母公司淨利", "¥B", fl("ni.fy{}"), "Verified", "Annual Report 2026 p.3；決算短信", 1000.0)
hrow("eps", "EPS（基本；已按 2022-10-01 一拆十調整；日圓）", "日圓", fl("eps.fy{}"), "Verified", SRC_IS, 1.0)
hrow("intinc", "利息收入（營業外）", "¥B", fl("intinc.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("eqinc", "權益法投資收益（營業外；主要為 The Pokémon Company）", "¥B", fl("eqinc.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("fxgain", "匯兌損益（營業外；正＝利益）", "¥B", fl("fxgain.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("plat", "Dedicated video game platform 營收（硬體＋軟體）", "¥B", fl("plat.fy{}"), "Verified", "決算說明資料（FY3/2023、FY3/2024、FY3/2025、FY3/2026）；十億日圓位")
hrowf("ip", "Mobile・IP related income, etc.（＝合併營收減 platform；公司揭露值差 0.01–0.12 為四捨五入）", "¥B", lambda y: f"={HCx('rev', y)}-{HCx('plat', y)}", "Derived", "合併營收減 platform 營收；公司揭露 IP 類別 56.1／56.7／104.0／81.3／73.5（事實總帳 ip.fy*）")
hrow("hwp", "硬體占 platform 營收比例", "比率", fl("hwp.fy{}"), "Verified", "決算說明資料 slide 5／7（FY3/2023–26 各版互核）")
hrowf("hw", "硬體營收（＝platform × 硬體占比）", "¥B", lambda y: f"={HCx('plat', y)}*{HCx('hwp', y)}", "Derived", "platform 營收 × 公司揭露硬體占比；公司未直接揭露硬體營收")
hrowf("sw", "軟體營收（含數位下載、追加內容、NSO；＝platform − 硬體）", "¥B", lambda y: f"={HCx('plat', y)}-{HCx('hw', y)}", "Derived", "同上；與 digital sales ÷ 數位占比互核（FY3/2026 407.6÷0.546＝746.5 對 745.8）")
hrow("dig", "Digital sales", "¥B", fl("dig.fy{}"), "Verified", "決算說明資料 slide 6／13", 1.0)
hrow("digp", "Digital 占 platform 軟體銷售比例", "比率", fl("digp.fy{}"), "Verified", "決算說明資料")
hrow("fpp", "第一方軟體占比（公司稱 first-party software proportion）", "比率", fl("fpp.fy{}"), "Verified", "決算說明資料 slide 5／7")
hrow("u1hw", "Switch 硬體（sell-in）", "百萬台", [fv(f"u1.hw.fy{y}") for y in Y5], "Verified", "決算說明資料；FY3/2026 3.80 來自 260508_5e 與 Annual Report p.16")
hrow("u1sw", "Switch 軟體（sell-in）", "百萬本", [fv(f"u1.sw.fy{y}") for y in Y5], "Verified", "同上")
hrow("u2hw", "Switch 2 硬體（sell-in；2025-06-05 發售）", "百萬台", [None, None, None, None, fv("u2.hw.fy2026")], "Verified", "決算說明資料 FY3/2026；Annual Report p.16")
hrow("u2sw", "Switch 2 軟體（sell-in）", "百萬本", [None, None, None, None, fv("u2.sw.fy2026")], "Verified", "同上")
hrow("rd", "研發費（R&D；列於銷管費）", "¥B", fl("rd.fy{}"), "Verified", "決算說明資料 slide 6／24")
hrow("ad", "廣告費（列於銷管費）", "¥B", fl("ad.fy{}"), "Verified", "決算說明資料 slide 6／24")
hrow("da", "折舊攤銷（現金流量表）", "¥B", fl("da.fy{}"), "Verified", "決算短信現金流量表（口徑與決算說明資料的「折舊」不同，見事實總帳 da.deck.fy26）")
hrow("capex", "資本支出（現金流量表：購入有形與無形固定資產）", "¥B", fl("capex.fy{}"), "Verified", "決算短信現金流量表（口徑與決算說明資料不同，見事實總帳 capex.deck.fy26）")
hrow("emp", "連結員工數（期末）", "人", fl("emp.fy{}"), "Verified", "Annual Report 2026 p.3", 1.0)
hrow("fxavg", "USD/JPY 期間平均匯率", "日圓/US$", fl("fx.fy{}"), "Verified", "決算說明資料 slide 5", 1.0)
HI.column_dimensions["A"].width = 54; HI.column_dimensions["I"].width = 70
def HC(key, y): return f"Hist!{'CDEFG'[y - 2022]}{HR[key]}"
for nm_, key_ in (("h_rev26", ("rev", 2026)), ("h_plat26", ("plat", 2026)), ("h_hw26", ("hw", 2026)), ("h_sw26", ("sw", 2026)), ("h_rd26", ("rd", 2026)), ("h_ad26", ("ad", 2026)),
                  ("h_sga26", ("sga", 2026)), ("h_cogs26", ("cogs", 2026)), ("h_emp26", ("emp", 2026)), ("h_ip26", ("ip", 2026)), ("h_u2hw26", ("u2hw", 2026)), ("h_u1hw26", ("u1hw", 2026)),
                  ("h_u2sw26", ("u2sw", 2026)), ("h_u1sw26", ("u1sw", 2026)), ("h_hwp26", ("hwp", 2026)), ("h_hw25", ("hw", 2025)), ("h_u1hw25", ("u1hw", 2025)), ("h_oi26", ("oi", 2026))):
    dn(nm_, "Hist!$" + "CDEFG"[key_[1] - 2022] + "$" + str(HR[key_[0]]))
# ---- 成本比率：五年最小平方法（營業成本 ＝ hc×硬體營收 ＋ sc×軟體營收 ＋ ic×IP 營收；n＝5，Derived）----
_hw = [fv(f"plat.fy{y}") * fv(f"hwp.fy{y}") for y in Y5]; _pl = [fv(f"plat.fy{y}") for y in Y5]
_sw = [p - h for p, h in zip(_pl, _hw)]; _ip = [fv(f"rev.fy{y}") / 1000 - p for y, p in zip(Y5, _pl)]; _cg = [fv(f"cogs.fy{y}") / 1000 for y in Y5]
_X = np.array([[h, s_, i] for h, s_, i in zip(_hw, _sw, _ip)]); _y = np.array(_cg)
_co, *_ = np.linalg.lstsq(_X, _y, rcond=None); _res = _X @ _co - _y
HC_R, SC_R, IC_R = (round(float(v), 4) for v in _co); RES_SD = float(np.std(_res, ddof=3)) if len(_res) > 3 else float("nan")
RES_MAX = float(np.max(np.abs(_res)))
# ================= In =================
IN["A1"] = "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁、不進目標價；情境 A／B／C 的驅動見最後一節「情境驅動對照」）。金額 ¥B；台數與本數 百萬；股數百萬股；每股與每本單價 日圓；硬體單價 千日圓。標記：Verified／Interested-party／Analogy／Assumed／Derived（Analogy、Assumed 給低／高區間；分配類參數對合併營收無影響者不給區間，見 README）"
IN["A2"] = f"事實總帳 data/facts_nintendo.csv；Tokenomics {TKV} 快照 {TKF}（只讀 IF_ 名稱）。評價日 2026-09-30、股價基準日 {PXDS}（讀 software_ai/data/px/closes_{PX.DATE}.csv，經 data/tools/px.py）。會計年度以結束年標示（FY2027＝2026-04～2027-03）。"
hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "說明", "來源誘因（Interested-party 列）"])
ROWS = []; INR = {}
def sec(t): ROWS.append(("sec", t))
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, item, unit, lo, base, hi, tag, src, note="", inc=""):
    if tag == "Interested-party" and not inc: inc = IV
    ROWS.append(_tdb.own_row((key, item, unit, lo, base, hi, tag, src, note, inc), __file__, has_src2=False))
D = datetime.date
sec("A. 日期、現價、股數與資產負債")
inp("data_date", "資料截止日", "日期", None, D(2026, 12, 7), None, "Derived", "本代理讀取日（財報實績到 2026-09-30；市場輸入 " + PXDS + "）")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDD, None, "Verified", f"software_ai/data/px/closes_{PX.DATE}.csv 列 NINTENDO（{PXDS}）")
inp("val_date", "評價日（最近可得資產負債表日：FY3/2027 上半期末）", "日期", None, D(2026, 9, 30), None, "Verified", fsrc("cash.h127"))
inp("tp_date", "目標時點＝EDATE(股價基準日,12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "原則第 10 節第 26 條")
inp("px", f"現價（{PXDS} 收盤）", "日圓", None, PXC["close"], None, "Verified", f"software_ai/data/px/closes_{PX.DATE}.csv 列 NINTENDO（{PXDS}；Yahoo Finance 日線收盤，未還原股利，經 data/tools/px.py）")
inp("sh_now", "流通股數（2026-09-30＝評價日；發行 1,287.260 減庫藏 134.341）", "百萬股", None, fv("sh.out"), None, "Verified", fsrc("sh.out"), "稀釋 EPS 列「—」，未見選擇權或 RSU 揭露；以流通股數為評價日股數。FY3/2026 末已註銷庫藏 11.43 百萬股")
inp("cash_0", "現金及存款（2026-09-30；決算短信）", "¥B", None, fv("cash.h127"), None, "Verified", fsrc("cash.h127"), "受限現金未揭露；存款含原始到期日超過 90 天者（屬短期投資，計入）")
inp("sec_0", "有價證券（短期；2026-09-30）", "¥B", None, fv("sec.h127"), None, "Verified", fsrc("sec.h127"), "資產負債表流動資產「Securities」；計入")
inp("inv_bk", "投資有價證券帳面值（非流動；含關聯公司；2026-09-30）", "¥B", None, fv("invsec.h127"), None, "Verified", fsrc("invsec.h127"))
inp("aff_bk", "其中非連結子公司及關聯公司帳面值（含 The Pokémon Company；2026-09-30 推算）", "¥B", None, fv("aff.h127"), None, "Derived", fsrc("aff.h127"), "拆分只在年報揭露；由 3 月底 278.251 滾到 9 月底，與投資有價證券總額同日，避免上半年的增加同時算進帳面與權益法倍數")
inp("eq_inc", "權益法投資收益五年平均（FY2022–FY2026）", "¥B", None, round(sum(fv(f"eqinc.fy{y}") for y in range(2022, 2027)) / 5000, 3), None, "Derived", fsrc("eqinc.fy2026"), "五年為 26.7、26.6、30.1、35.1、82.8；最近一年由 Pokémon 新作推高，取五年平均")
inp("eq_mult", "權益法投資收益的估值倍數（本益比）", "倍", 10.0, 15.0, 25.0, "Assumed", "自設；The Pokémon Company 未上市，沒有市場價格", "約 6.9 倍即等於帳面值；上市遊戲同業本益比多在 20 倍以上")
inp("inv_v", "投資有價證券估值（關聯公司帳面值換成權益法收益五年平均 × 倍數，其餘照帳面）", "¥B", 510.0, "=inv_bk-aff_bk+eq_inc*eq_mult", 1510.0, "Assumed", "權益法投資收益不在 FCFF 內，只計帳面值會漏掉這塊價值", "低＝全部按帳面值（v0.1 的做法）；高＝帳面值加 10 倍近期年收益 100 十億日圓")
inp("fin_lease", "租賃負債（2026-03-31：流動 1.895＋非流動 5.617；有價證券報告書借入金等明細表；半期報告書沒有單列）", "¥B", None, fv("lease.fy26"), None, "Verified", fsrc("lease.fy26"), "無短期借入金、無社債；決算短信簡明資產負債表未單列；2026-03-31 數字當評價日近似")
inp("debt_0", "借款（資產負債表無借款科目；資料商稱無負債）", "¥B", None, fv("debt.h127"), None, "Derived", fsrc("debt.h127"))
inp("mi_0", "非控制權益（2026-09-30）", "¥B", None, fv("mi.h127"), None, "Verified", fsrc("mi.h127"), "G8：只在 DCF 股權橋扣一次；Comparable 用市值口徑的 P/S，不再扣（v0.2 更正）")
inp("div_int", "FY3/2027 中間股利（每股；已公告，基準日 2026-09-30，2026-12 支付）", "日圓", None, fv("dps.int27"), None, "Verified", fsrc("dps.int27"))
inp("div_pay", "已宣告未付中間股利（每股 76 日圓 × 流通股；現金 cash_0 內含）", "¥B", None, "=div_int*sh_now/1000", None, "Derived", fsrc("dps.int27"), "評價日現金含此筆，對除息後股東不屬於估值，從股權價值扣除")
sec("B. 命題模組（自建，待 unit_economics 擴充）：硬體 ＝ Switch 2／Switch 台數 × 單價（世代循環）；軟體 ＝ 本數（平均安裝基數 × 每台年購買本數）× 每本營收")
inp("s2_h1", "Switch 2 硬體 FY2027 上半期 sell-in（實績）", "百萬台", None, fv("u2.hw.h127"), None, "Verified", fsrc("u2.hw.h127"), "Q1 3.82、Q2 2.67；上年同期 10.36（−37.4%）")
inp("s1_h1", "Switch 硬體 FY2027 上半期 sell-in（實績）", "百萬台", None, fv("u1.hw.h127"), None, "Verified", fsrc("u1.hw.h127"), "上年同期 1.89")
inp("s2sw_h1", "Switch 2 軟體 FY2027 上半期 sell-in（實績）", "百萬本", None, fv("u2.sw.h127"), None, "Verified", fsrc("u2.sw.h127"))
inp("s1sw_h1", "Switch 軟體 FY2027 上半期 sell-in（實績；含 Tomodachi Life 8.81 百萬本）", "百萬本", None, fv("u1.sw.h127"), None, "Verified", fsrc("u1.sw.h127"))
inp("s2_base_sep", "Switch 2 硬體累計 sell-in（2026-09-30）", "百萬台", None, fv("cum.u2.hw"), None, "Verified", fsrc("cum.u2.hw"), "＝FY2026 19.86＋上半期 6.49，與公司累計表相符")
inp("s1_base_sep", "Switch 硬體累計 sell-in（2026-09-30）", "百萬台", None, fv("cum.u1.hw"), None, "Verified", fsrc("cum.u1.hw"))
inp("s2_h2r", "Switch 2 硬體 FY2027 下半期 ÷ 上半期（台數）", "倍", 0.9, 1.5424, 1.8, "Interested-party", "公司 FY3/2027 計畫 16.50 百萬台（Interested-party；2026-05-08 公布、2026-11-05 維持）÷ 上半期實績 6.49 − 1＝1.54。Switch 歷年下半期÷上半期：FY3/2019 2.34（11.88÷5.07）、FY3/2020 2.03、FY3/2021 1.30、FY3/2022 1.79、FY3/2023 1.69、FY3/2024 1.30、FY3/2025 1.29，中位 1.69，計畫落在範圍內（上半期台數：任天堂決算經 nintendoeverything、videogameschronicle、vgchartz 轉載，及 https://nintendo.co.jp/ir/pdf/2024/241105_5e.pdf）。原基準 1.2 低於 Switch 任何一年，只高於 Switch 2 發售年的 0.92，沒有依據，改掉", "承重：計畫可能達不到。日本 5 月漲價後 12-07 至 12-13 單週 81,532 台，年減 57%（ixbt.games，2026-12-21）；美歐 9 月漲價。另一邊，Bloomberg 報導公司要求供應商全年生產約 2,000 萬台（wccftech 轉述，2026-05-22）。低案 0.9 接近發售年的 0.92，高案 1.8 接近 FY3/2022")
inp("s2_g28", "Switch 2 硬體 FY2028 sell-in 較 FY2027 年增", "比率", -0.15, 0.10, 0.25, "Analogy", "Switch（Verified）第 2–5 個年度年增：FY3/2019 +13%（15.05→16.95）、FY3/2020 +24%（→21.03）、FY3/2021 +37%（→28.83）；之後 FY3/2022–26 −20%／−22%／−13%／−31%／−65%（事實總帳 u1.hw.fy*）。Switch 2 為更前載的發售（FY2026 上半期 10.36、FY2027 上半期 −37%），基準取類比第一年增幅 13% 的折扣值 +10%；只有一個前代機種可類比，峰值年份不可知", "首要承重變數（世代循環）")
inp("s2_g29", "Switch 2 硬體 FY2029 sell-in 較 FY2028 年增", "比率", -0.15, 0.0, 0.25, "Analogy", "同上：Switch 年增 +13%／+24%／+37% 後見頂（第 5 個年度）；FY2029 為 Switch 2 第 4 個年度，基準取持平", "世代循環承重變數")
inp("s2_dec", "Switch 2 硬體 FY2030 起年降幅", "比率", 0.08, 0.15, 0.25, "Analogy", "類比 Switch 見頂後 FY3/2022–25 年降 20%／22%／13%／31%（平均 21.5%）；Switch 2 取較緩的 15%（區間 8%–25%）", "承重 Analogy")
inp("s1_h2r", "Switch 硬體 FY2027 下半期 ÷ 上半期（台數）", "倍", 0.5, 0.8, 1.1, "Assumed", "FY3/2026 Switch 下半期÷上半期＝1.92÷1.89＝1.02；FY3/2025＝1.29；公司計畫 FY3/2027 全年 2.00 隱含 0.57（Interested-party）", "")
inp("s1_dec", "Switch 硬體 FY2028 起年降幅", "比率", 0.20, 0.35, 0.50, "Assumed", "FY3/2026 −65%（Switch 2 替代）；FY3/2023–25 −13%～−31%", "Switch 對營收影響小（約 5%）")
inp("asp_s1", "Switch 硬體平均單價（出貨價，千日圓；FY2027 起持平）", "千日圓", 40.0, 46.0, 52.0, "Assumed", "Derived 錨點：FY3/2025 硬體營收 473.5 ÷ 10.80 百萬台＝43.8 千日圓（Switch 2 發售前；FY3/2022–25 為 34.4／39.2／43.5／43.8）；FY3/2027 匯率與漲價略高於 FY3/2025，取 46", "分不出來：公司不揭露各機型硬體營收；Switch 與 Switch 2 單價拆分以本假設為準")
inp("s2_pr", "Switch 2 硬體 FY2027 下半期單價較上半期上調（2026-09-01 美歐調漲效應）", "比率", 0.0, 0.05, 0.09, "Assumed", "2026-05-25 日本 49,980→59,980（+20.0%）已大部分反映在上半期；2026-09-01 美國 US$449.99→499.99（+11.1%）、歐洲 €469.99→499.99（+6.4%）；美洲＋歐洲占 FY3/2026 營收 64.2%（事實總帳 reg.*）", "")
inp("s2_pa", "Switch 2 硬體單價年變動（FY2028 起；含折扣與機型組合，匯率另計）", "比率", -0.05, 0.0, 0.03, "Assumed", "Switch 單價 FY3/2022–25 年增約 +8%（匯率貶值與機型組合）；成熟期降價傳統無證據", "")
inp("fx", "USD/JPY（FY2027 下半期起全期持平；取 FY2027 上半期平均）", "日圓/US$", 140.0, fv("fx.h127"), 165.0, "Verified", fsrc("fx.h127"), "低＝公司計畫假設 150 與更強日圓的 140（區間下緣）；高＝165；即期 " + f"{PX.fx('USDJPY')['rate']:.2f}（{PX.fx('USDJPY')['date']}）僅作參考")
inp("fx_ref", "上半期單價與每本營收所含匯率（FY2027 上半期平均）", "日圓/US$", None, fv("fx.h127"), None, "Verified", fsrc("fx.h127"), "fx＝fx_ref 時匯率傳導係數為 1")
inp("os", "海外銷售占比（FY2027 上半期；匯率傳導係數）", "比率", None, fv("os.h127"), None, "Verified", fsrc("os.h127"), "日圓計價營收隨匯率的傳導以此近似")
inp("h2s", "Switch 2 軟體下半期每台購買本數 ÷ 上半期（季節係數）", "倍", 1.0, 1.2, 1.4, "Assumed", "FY3/2026 Switch 2 下半期軟體 28.10 ÷ 平均基數 15.1＝1.86 對上半期 20.62 ÷ 5.2＝；Switch FY3/2025 下半期÷上半期軟體本數＝1.21", "")
inp("s1sw_h2r", "Switch 軟體 FY2027 下半期 ÷ 上半期（本數）", "倍", 0.6, 0.9, 1.2, "Assumed", "FY3/2026 實績 1.22（含 Pokémon Legends Z-A 年末檔）；公司計畫 FY3/2027 全年 105.00 隱含 0.60（Interested-party，不作基準）；基準取兩者中點約 0.9", "")
inp("att_dec", "Switch 2 每台年購買本數年降（FY2028 起）", "比率", 0.10, 0.18, 0.28, "Analogy", "類比 Switch 的每平均安裝基數年購買本數（Derived；FY3/2019–26 軟體 ÷ 平均基數）：4.5／3.7／3.3／2.45／1.83／1.50／1.06／0.89，逐年 −17%／−12%／−26%／−25%／−18%／−29%／−16%（平均約 −20%）；Switch 2 FY2027 已在 2.3，取 18%", "承重 Analogy（僅一個前代機種）")
inp("att1_dec", "Switch 每台年購買本數年降（FY2028 起）", "比率", 0.12, 0.22, 0.32, "Analogy", "同上：Switch 自身 FY2023–FY2026 平均 −22%", "")
inp("rpu_h2s", "每本軟體營收 FY2027 下半期 ÷ 上半期", "倍", 0.85, 1.0, 1.1, "Assumed", "FY3/2026：上半期 3,477 日圓、下半期 4,446 日圓；FY3/2027 上半期 4,556 日圓（第一方占比 76.6%、數位占比 60.7%、匯率 159.29）；基準取持平", "每本營收含第一方全額與第三方權利金、數位與追加內容、NSO，第一方占比是主要變動因子")
inp("pi", "軟體定價與組合：每本營收年變動（排除匯率與 AI 侵蝕；FY2028 起）", "比率", -0.04, 0.0, 0.03, "Assumed", "FY3/2022–26 每本軟體營收 3,598／3,928／4,428／3,925／4,017 日圓（Derived；無明確趨勢，含匯率與第一方占比變動）；公司稱軟體定價逐款個別決定（簡報會 Q3）", "承重 Assumed")
sec("B2. IP 相關收入（電影與影像、智慧型裝置內容、權利金、周邊；FY2027 上半期含 The Super Mario Galaxy Movie）")
inp("ip_h1", "IP related income, etc.（FY2027 上半期實績）", "¥B", None, fv("ip.h127"), None, "Verified", fsrc("ip.h127"), "上年同期 33.3；FY3/2022–26：56.1／56.7／104.0／81.3／73.5")
inp("ip_h2", "IP related income, etc.（FY2027 下半期估）", "¥B", 20.0, 30.0, 45.0, "Assumed", "FY3/2026 下半期＝73.5−33.3＝40.2；上半期含電影上映集中；真人 Zelda 電影日期未查", "")
inp("ip_28", "IP related income, etc.（FY2028）", "¥B", 60.0, 80.0, 110.0, "Assumed", "FY3/2022–26 範圍 56–104（電影年 FY3/2024 104）", "")
inp("g_ip", "IP related income, etc. 年增（FY2029 起）", "比率", -0.05, 0.03, 0.10, "Assumed", "無證據；公司稱將持續推出電影與影像內容（簡報會 Q4）", "")
sec("B3. 上半期實績（供 DCF 下半期欄；FY2027 下半期＝全年模型值減上半期實績）")
inp("h1_rev", "FY2027 上半期營收（實績）", "¥B", None, fv("rev.h127") / 1000, None, "Verified", fsrc("rev.h127"))
inp("h1_rev_py", "FY2026 上半期營收（實績）", "¥B", None, fv("rev.h126") / 1000, None, "Verified", fsrc("rev.h126"))
inp("h1_oi", "FY2027 上半期營業利益（實績）", "¥B", None, fv("oi.h127") / 1000, None, "Verified", fsrc("oi.h127"), "含 IEEPA 關稅退款約 300 百萬美元（≈¥47.8B）列為營業成本減項")
inp("h1_oi_py", "FY2026 上半期營業利益（實績）", "¥B", None, fv("oi.h126") / 1000, None, "Verified", fsrc("oi.h126"))
inp("h1_cogs", "FY2027 上半期營業成本（實績）", "¥B", None, fv("cogs.h127") / 1000, None, "Verified", fsrc("cogs.h127"))
inp("h1_sga", "FY2027 上半期銷管費（實績）", "¥B", None, fv("sga.h127") / 1000, None, "Verified", fsrc("sga.h127"))
inp("h1_non", "FY2027 上半期營業外收支淨額（經常利益減營業利益；含權益法收益 60.8、利息 26.7、匯兌損失 7.3）", "¥B", None, (fv("ord.h127") - fv("oi.h127")) / 1000, None, "Derived", fsrc("ord.h127"))
inp("plat_h1", "FY2027 上半期 platform 營收（＝營收減 IP 62.7）", "¥B", None, "=h1_rev-ip_h1", None, "Derived", fsrc("ip.h127"), "公司未直接列 platform 半年營收；以營收減 IP 類別推得（IP 類別含四捨五入 0.05）")
inp("hwp_h1", "硬體占 platform 營收比例（FY2027 上半期；Q1 55.3%）", "比率", None, fv("hwp.h127"), None, "Verified", fsrc("hwp.h127"), "上年同期 73.2%（Switch 2 發售）")
inp("hw_h1", "硬體營收（FY2027 上半期；platform × 硬體占比）", "¥B", None, "=plat_h1*hwp_h1", None, "Derived", fsrc("hwp.h127"))
inp("sw_h1", "軟體營收（FY2027 上半期；platform − 硬體；與 digital 249.6 ÷ 60.7% 互核）", "¥B", None, "=plat_h1-hw_h1", None, "Derived", fsrc("digp.h127"), "互核：249.6 ÷ 0.607＝411.2")
inp("asp2_h1", "Switch 2 硬體平均單價（FY2027 上半期；千日圓；扣除 Switch 以 asp_s1 估）", "千日圓", None, "=(hw_h1-s1_h1*asp_s1)/s2_h1", None, "Derived", "決算說明資料硬體占比與 sell-in；Switch 單價為 Assumed", "分不出來：機型單價拆分取決於 asp_s1；FY3/2026 同法推得約 66 千日圓")
inp("rpu_h1", "每本軟體營收（FY2027 上半期；日圓/本）", "日圓/本", None, "=sw_h1*1000/(s2sw_h1+s1sw_h1)", None, "Derived", "軟體營收 ÷（Switch 2 與 Switch 軟體 sell-in 本數）", "FY3/2026 上半期 3,477、下半期 4,446")
inp("b2_26", "Switch 2 硬體累計（FY2026 末）", "百萬台", None, "=h_u2hw26", None, "Verified", fsrc("u2.hw.fy2026"))
inp("b1_26", "Switch 硬體累計（FY2026 末＝累計減上半期）", "百萬台", None, "=s1_base_sep-s1_h1", None, "Derived", fsrc("cum.u1.hw"))
inp("att2_h1", "Switch 2 每台（平均安裝基數）上半期購買本數", "本/台", None, "=s2sw_h1/((b2_26+s2_base_sep)/2)", None, "Derived", fsrc("u2.sw.h127"), "FY3/2026 下半期（發售後）約 1.86")
sec("C. 成本：硬體與軟體分開（營業成本＝hc×硬體營收＋sc×軟體營收＋ic×IP 營收；五年最小平方法，n＝5）")
inp("hc", "硬體成本率（營業成本占硬體營收；FY3/2022–26 最小平方法）", "比率", 0.82, HC_R, 0.96, "Derived", f"事實總帳 cogs.fy*、plat.fy*、hwp.fy*；n＝5、三係數、殘差最大 {RES_MAX:.1f} 十億日圓（FY3/2025 +28、FY3/2023 −20、FY3/2024 −24）", f"硬體毛利率約 {100 * (1 - HC_R):.0f}%；樣本只有 5 年且含不同機型世代，標準誤未估")
inp("sc", "軟體成本率（營業成本占軟體營收）", "比率", 0.04, SC_R, 0.20, "Derived", "同上最小平方法；含第三方權利金近零成本，故軟體毛利率偏高", "樣本內三係數相關性高；低／高案涵蓋第一方開發成本攤銷的可能")
inp("ic", "IP 相關收入成本率（營業成本占 IP 營收）", "比率", 0.15, IC_R, 0.50, "Derived", "同上最小平方法", "占營收 3%–6%，影響小")
inp("hwx_27", "FY2027 下半期零組件（記憶體）與關稅額外成本（占硬體營收；高於最小平方法成本率的部分）", "比率", 0.06, 0.10, 0.16, "Assumed", "Derived 錨點：FY2027 上半期營業成本 479.6（含關稅退款 −47.8）對最小平方法預測 482.7 的差，去掉退款後約 +44.7＝硬體營收 9.1%；公司稱下半期衝擊大於上半期（簡報會 Q5，Interested-party）；公司計畫全年約 100.0 十億日圓（Interested-party，不作基準）", "承重 Assumed")
inp("hwx_28", "FY2028 起零組件額外成本（占硬體營收）", "比率", 0.0, 0.05, 0.12, "Assumed", "無證據；記憶體價格週期不可知；基準取下半期基準的一半", "")
inp("rd_h1", "研發費（FY2027 上半期實績）", "¥B", None, fv("rd.h127"), None, "Verified", fsrc("rd.h127"), "上年同期 82.4")
inp("ad_h1", "廣告費（FY2027 上半期實績）", "¥B", None, fv("ad.h127"), None, "Verified", fsrc("ad.h127"), "上年同期 64.7")
inp("oth_h1", "其他銷管費（FY2027 上半期＝銷管費減研發減廣告）", "¥B", None, "=h1_sga-rd_h1-ad_h1", None, "Derived", fsrc("sga.h127"), "上年同期 106.2；FY3/2026 全年 226.3")
inp("rd_h2r", "研發費 FY2027 下半期 ÷ 上半期", "倍", 0.9, 1.0, 1.2, "Assumed", "FY3/2026 下半期÷上半期＝95.5÷82.4＝1.16；公司計畫全年 190.0（Interested-party，隱含 0.97）", "")
inp("rd_g", "研發費年增（FY2028 起，AI 節省前）", "比率", 0.0, 0.03, 0.08, "Assumed", "FY3/2022–26 研發費 102.1→177.9（年複合 14.9%，含 Switch 2 開發高峰）；占營收 6.0%–12.3%；基準取名目薪資成長約 3%，高案 8%", "G3：無證據不假設規模經濟，也不外推開發高峰的增速")
inp("ad_h2_r", "廣告費占營收（FY2027 下半期）", "比率", 0.045, 0.055, 0.075, "Assumed", "FY3/2026 下半期 80.0÷1,213.5＝6.6%；FY2027 上半期 53.4÷966.0＝5.5%；公司計畫全年 120.0（Interested-party）", "")
inp("ad_r", "廣告費占營收（FY2028 起）", "比率", 0.045, 0.055, 0.07, "Assumed", "FY3/2022–26：5.5%／5.9%／6.2%／7.4%／6.3%", "")
inp("oth_h2r", "其他銷管費 FY2027 下半期 ÷ 上半期", "倍", 0.9, 1.0, 1.1, "Assumed", "FY3/2026 下半期÷上半期＝120.1÷106.2＝1.13", "")
inp("oth_g", "其他銷管費年增（FY2028 起）", "比率", 0.0, 0.02, 0.05, "Assumed", "FY3/2022–26 其他銷管費 157.4／176.2／183.4／197.2／226.3（年增 9.5%，部分隨營收）；基準取 2%（營收下降期不隨營收縮）", "G3：無證據不假設規模經濟")
inp("emp_g", "員工數年增（推論成本基數）", "比率", 0.0, 0.03, 0.06, "Assumed", "FY3/2022–26 員工 6,717→8,666（年增 6.6%）", "")
inp("nonop_h2", "營業外收支淨額（FY2027 下半期）", "¥B", 50.0, 80.0, 110.0, "Assumed", "上半期 84.2（權益法 60.8、利息 26.7、匯兌 −7.3）；下半期匯兌為 0、權益法與利息約持平", "")
inp("nonop", "營業外收支淨額（年；FY2028 起：利息收入約 50＋權益法投資收益約 100）", "¥B", 90.0, 150.0, 200.0, "Assumed", "FY3/2022–26 利息收入 3.3／25.5／51.4／56.2／46.1；權益法收益 26.7／26.6／30.1／35.1／82.8（Pokémon 相關作品年增）；匯兌不預測", "承重度低（不進 FCFF）")
sec("E. AI 推論成本（只讀 Tokenomics 快照；公司未揭露）")
tf, tc, td, tm = (TKI[n]["values"] for n in ("IF_TaskTokFresh", "IF_TaskTokCached", "IF_TaskTokDec", "IF_TaskTokMult"))
def blend(t): return (tf[0] * TKI[f"IF_PriceFresh_{t}"]["values"] + tc[0] * TKI[f"IF_PriceCached_{t}"]["values"] + td[0] * TKI[f"IF_PriceOut_{t}"]["values"]) / (tf[0] + tc[0] + td[0])
inp("chat_tok", "一般聊天每次請求總 token（新鮮＋快取＋decode）", "tok", None, tf[0] + tc[0] + td[0], None, "Derived", f"Tokenomics {TKV} IF_TaskTokFresh／Cached／Dec 第 1 欄加總（快照 {TKF}）")
inp("tok_mult", "每個 AI 工具任務的 token 倍數（相對一般聊天）", "倍", tm[1], tm[2], tm[3], "Analogy", f"Tokenomics {TKV} IF_TaskTokMult：0.1 小時任務 {tm[1]:.2f}、0.5 小時任務 {tm[2]:.1f}、2 小時任務 {tm[3]:.1f}", "公司未揭露（未找到）；以 0.5 小時人類任務類比")
inp("ptok", "向模型商購買的 token 市價（依一般聊天的新鮮／快取／輸出 token 比例混合；Luna／Terra／Sol 三層）", "US$/百萬 token", blend("Luna"), blend("Terra"), blend("Sol"), "Analogy", f"Tokenomics {TKV} IF_PriceFresh／Cached／Out（Luna／Terra／Sol）", "選哪一層屬類比；公司未揭露採用何種模型。全成本 IF_FullCostDefault 只是模型商成本下限，不用")
inp("tpd", "每名員工每年 AI 工具任務數", "任務/人年", 200.0, 1500.0, 6000.0, "Assumed", "公司未揭露（未找到）；管理層對生成式 AI 於遊戲內容持審慎態度（" + fsrc("ai.policy") + "）", "承重度低：基準成本占營收約 0.01%")
sec("F. 稅、股東回饋與現金流")
inp("te", "有效稅率（所得稅 ÷ 稅前；FY3/2026 25.4%、FY3/2025 25.1%、FY3/2024 27.9%、FY3/2023 28.0%；FY2027 上半期 26.5%）", "比率", 0.24, 0.26, 0.29, "Derived", "決算短信：FY3/2026 144,101 ÷ 568,194", "")
inp("payout", "配息率（占歸屬淨利）", "比率", 0.50, 0.60, 0.70, "Interested-party", fsrc("div.policy"), "FY3/2026 實際 59.6%、FY3/2025 50.1%、FY3/2024 50.1%；公司 FY3/2027 預告 162 日圓＝指引 EPS 268.90 的 60.2%")
inp("sbc_r", "股票薪酬占營收（明確期最後一年；金額極小，G13：超過 15% 才適用，本模型不適用）", "比率", None, 0.0, None, "Assumed", "有價證券報告書第 40–42 頁：董事限制型股票 FY2026 費用 85 百萬日圓，占營收 0.004%", "G13 量測：占比 0.004%，以 0 計")
inp("sbc_ab", "股票薪酬加回對照（占營收；只作對照，不進加權目標價）", "比率", 0.0, 0.0000367, 0.003, "Verified", "有價證券報告書：FY2026 費用 85 百萬日圓 ÷ 營收 2,313 十億日圓", "")
inp("bb", "庫藏股買回（每年）", "¥B", 0.0, 0.0, 100.0, "Assumed", "FY3/2026 買回 99.9（2026-03）；FY3/2025、FY3/2024 為 0；FY2027 上半期無買回公告", "")
inp("dan_r", "折舊攤銷占營收（現金流量表口徑）", "比率", 0.006, 0.008, 0.012, "Derived", "FY3/2022–26：0.6%／0.7%／1.1%／1.3%／0.7%", "")
inp("capex_r", "資本支出占營收（現金流量表口徑）", "比率", 0.008, 0.013, 0.030, "Derived", "FY3/2022–26：0.4%／1.4%／1.0%／1.6%／1.2%；決算說明資料口徑 FY3/2026 2.1%、公司 FY2027 計畫 3.7%（Interested-party）為高案依據", "")
inp("nwc_pct", "營運資金（應收＋存貨−應付）占營收：FY2027 年底及以後", "比率", 0.12, 0.20, 0.30, "Assumed", "FY3/2026 末 451.2÷2,313.1＝19.5%；FY3/2025 末約 395.2÷1,164.9＝33.9%（Switch 2 發售前備料）；2026-09-30 621.1（存貨 814.6，零組件備料）", "承重 Assumed：下半期存貨回落是現金流入（約 200），可能不發生")
inp("nwc_26", "營運資金（FY2026 末＝應收 147.485＋存貨 539.804−應付 236.082）", "¥B", None, fv("ar.fy26") + fv("inv.fy26") - fv("ap.fy26"), None, "Derived", fsrc("inv.fy26"))
inp("nwc_sep", "營運資金（2026-09-30＝應收 177.137＋存貨 814.570−應付 370.654）", "¥B", None, fv("ar.h127") + fv("inv.h127") - fv("ap.h127"), None, "Derived", fsrc("inv.h127"))
sec("G. 折現率與目標價規則")
inp("rf", f"無風險利率（日本 10 年期公債，{PXR['date']}）", "比率", None, PXR["value"], None, PXR["tag"], PXR["source"], f"讀 market_params_{PX.DATE}.json；{PXR['note']}")
inp("beta_sa", "Beta：stockanalysis（5 年；本公司來源 1；僅此一個來源）", "—", None, fv("beta.sa"), None, "Verified", "DCF 規格第 2 節／G12 第 2 條；" + fsrc("beta.sa"), "Yahoo Finance 欄位無值、investing.com 抓取被拒：本公司只有一個 β 來源，規格要求兩個來源，區間以 Sens 補（低＝未調整 0.21，高＝1.0）")
_pb = sorted(fv(f"peer.beta.{k}") for k in ("capcom", "konami", "squareenix", "bandainamco", "koeitecmo", "nexon", "ttwo"))[3]
inp("beta_peer", "同業 Beta 中位數（七家；只作 Sens 對照，不是本公司 Beta 來源）", "—", None, _pb, None, "Derived", "七家 5 年 Beta 0.49／0.38／0.33／0.11／0.28／0.57／0.92 中位數（取自 Capcom 研究包，本代理未重取）", "")
inp("beta", "Beta（stockanalysis 單一來源 Blume 調整：0.67×原值＋0.33）", "—", fv("beta.sa"), "=0.67*beta_sa+0.33", 1.0, "Derived", "DCF 規格第 2 節（只有一個來源，標明）；低＝未調整 0.21；高＝1.0（市場）", "承重：β 0.47 使 WACC 約 5.1%，終值乘數高；高案 1.0 時 WACC 約 7.7%；對照讀數：七家同業 5 年 Beta 中位 0.38 的 Blume 調整為 0.585（見 beta_peer 與 Sens 對照案）；收盤歷史只有兩個日期，無法自算回歸當第二來源")
inp("wacc_adj", "WACC 加減（Sens 用，基準 0）", "pp", -0.01, 0.0, 0.01, "Assumed", "DCF 規格第 4 節：WACC ±1pt")
inp("erp", "股權風險溢酬", "比率", 0.04, 0.05, 0.06, "Assumed", "DCF 規格預設 5%")
inp("g_tv", "永續成長率（RONIC＝WACC）", "比率", 0.01, 0.02, 0.03, "Assumed", "DCF 規格預設 3%、敏感度 2–4%；日圓名目取 2% 並寫明")
inp("tv_cyc", "終值基準 NOPAT：1＝FY2028–FY2032 平均（基準）；0＝只用 FY2032（世代末段）", "0／1", 0, 1, None, "Assumed", "FY2032 是 Switch 2 世代末段，把谷底利益永續下去不合理；實際的谷底年 FY3/2025 仍有營業利益 282.6 十億日圓、營業利益率 24.3%（年報，Verified）", "平均法等於假設下一代主機接得上；換代初期要補回的營運資金約 83 十億日圓沒有扣，約每股 29 日圓；低＝0 的結果列 Sens")
inp("tv_alt", "終值方法（0＝NOPAT×(1−g÷RONIC)，基準；1＝替代法 FCFF×(1+g)）", "開關", None, 0.0, 1.0, "Assumed", "DCF 規格第 4 節要求的敏感度案；Sens 以 1 為對照", "本模型無延伸期，替代法與基準不同值，有鑑別力")
inp("w_dcf", "DCF 權重（Comparable 為 1 減本值）", "比率", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節預設各半")
RMSRC = "software_ai/data/relmult_hist/out/nintendo.json（groups.all；方法 v2；窗口 20 季）"
inp("cm_adj", "相對倍數 rel_mult（本公司 ÷ 同業中位；geo_base＝PS 讀數〔PSG 有效點 8 < 12 不進基準〕，在本公司 20 季範圍內，不需夾住；低／高＝20 季最低／最高）", "倍", RM["ps_stats"]["min"], min(max(RM["geo_base"], RM["ps_stats"]["min"]), RM["ps_stats"]["max"]), RM["ps_stats"]["max"], "Derived", RMSRC,
    "base_source：" + RM["base_source"] + "。同業 7 家：Capcom、Konami、Square Enix、Bandai Namco、Koei Tecmo、Nexon、Take-Two；Comparable 主腿為 P/S 口徑（G6）")
inp("rm_ps", "PS 相對值讀數（20 季中位數；Sens 案 ps_only）", "倍", None, RM["ps_reading"], None, "Derived", RMSRC, "PS＝市值÷TTM 營收；範圍 %.2f–%.2f" % (RM["ps_stats"]["min"], RM["ps_stats"]["max"]))
inp("rm_psg", "PSG 相對值讀數（僅參考：有效點 8，未達 12 季門檻，不進基準）", "倍", None, RM["psg_reading"], None, "Derived", RMSRC, "PSG＝PS÷TTM 營收年增(pt)；psg_reading_ref_only")
inp("rm_psgm", "PSG 相對值中位數（8 點；未乘成長比）", "倍", None, RM["psg_stats"]["median"], None, "Derived", RMSRC, "範圍 %.2f–%.2f" % (RM["psg_stats"]["min"], RM["psg_stats"]["max"]))
inp("rm_gco", "本公司 TTM 營收年增（%s；與同業中位同一季）" % RM["growth_ratio"]["quarter"], "比率", None, RM["growth_ratio"]["company_g"], None, "Derived", RMSRC, "TTM（NTM 未取得）；含 Switch 2 發售年的基期效應")
inp("rm_gpe", "同業中位 TTM 營收年增（%s）" % RM["growth_ratio"]["quarter"], "比率", None, RM["growth_ratio"]["peer_median_g"], None, "Derived", RMSRC, "%d 家同業有該季資料點（門檻 %d）" % (RM["growth_ratio"]["n_peers"], RM["growth_ratio"]["threshold"]))
inp("rm_gr", "成長比（本公司年增 ÷ 同業中位年增）", "倍", None, RM["growth_ratio"]["value"], None, "Derived", RMSRC, "解釋 PSG 讀數為何極端")
PPSRC = f"software_ai/data/relmult_hist/out/{PPF}（companies.nintendo；Derived：{PXDS} 收盤市值÷最新 TTM 營收；股數與 TTM 營收見 data/px/peer_fundamentals_{PX.DATE}.csv）"
TTMQ = {"CAPCOM": "TTM 營收季末 2026-09-30", "KONAMI": "TTM 營收 576,810 百萬日圓疑偏高（比 6-30 季表 TTM 526,237 高 9.6%，共用檔標「輸入值疑誤」；照實使用，P/S 可能低估）", "SQUAREENIX": "TTM 營收季末 2026-06-30（9-30 季未收錄）",
        "BANDAINAMCO": "TTM 營收季末 2026-06-30（9-30 季未收錄）", "KOEITECMO": "TTM 營收季末 2026-06-30（9-30 季未收錄）", "NEXON": "TTM 營收季末 2026-06-30 附近（共用檔：股數為推定、沿用）", "TTWO": "TTM 營收口徑與季表加總不一致（共用檔備註，原因未查明；沿用概覽頁）"}
for key, nm, tk in (("capc", "Capcom", "CAPCOM"), ("kona", "Konami", "KONAMI"), ("sqex", "Square Enix", "SQUAREENIX"), ("bnam", "Bandai Namco", "BANDAINAMCO"),
                    ("koei", "Koei Tecmo", "KOEITECMO"), ("nexo", "Nexon", "NEXON"), ("ttwo", "Take-Two", "TTWO")):
    stale = tk in PPG["stale"]
    gaap = "US GAAP" if tk == "TTWO" else "日本會計準則／IFRS（未逐家核對；P/S 不受會計準則差異影響）"
    inp("ps_" + key, f"同業 P/S（TTM）：{nm}（{PXDS}；{gaap}" + ("；逾期" if stale else "") + "）", "倍", None, PPP[tk], None, "Derived", PPSRC,
        f"價格日 {PXDS}，" + ("逾期" if stale else "未逾期") + f"；{TTMQ[tk]}")
inp("ps_med", "同業 P/S 中位數（七家；Comparable 主腿；Sens 案改為資料庫最近一季中位）", "倍", None, "=MEDIAN(ps_capc,ps_kona,ps_sqex,ps_bnam,ps_koei,ps_nexo,ps_ttwo)", None, "Derived", PPSRC, "資料庫 %s 季末中位（%d 家有點）為 %.2f（對照案 ps_db）；G7；逾期家數 %d" % (PPG["db_last_quarter"]["q"], PPG["db_last_quarter"]["n_peers"], PPG["db_last_quarter"]["median"], PPG["n_stale"]))
inp("ps_db", "對照：同業 P/S 資料庫最近一季（%s）中位數（Sens 案用）" % PPG["db_last_quarter"]["q"], "倍", None, PPG["db_last_quarter"]["median"], None, "Derived", PPSRC, "季末列，%d 家同業有該季資料點，相對現價日逾期" % PPG["db_last_quarter"]["n_peers"])
inp("ps_cp", f"本公司 P/S（TTM；{PXDS}）", "倍", None, PP["own_ps"], None, "Derived", PPSRC, "TTM 營收＝FY2026 2,313.051＋上半期 FY2027 966.041−上半期 FY2026 1,099.565＝2,179.527 十億日圓（與共用檔一致）；市值含約 19% 的現金與有價證券")
inp("tp_wA", "情境權重 A", "比率", None, 0.25, None, "Assumed", "DCF 規格第 3 節預設 25／50／25")
inp("tp_wB", "情境權重 B", "比率", None, 0.50, None, "Assumed", "同上")
inp("tp_wC", "情境權重 C", "比率", None, 0.25, None, "Assumed", "同上")
inp("cons_tp", "賣方平均目標價（27 家；頁面 2026-09-26，早於 H1 決算；只作對照，不進模型）", "日圓", 5000, fv("cons.tp"), 21260, "Interested-party", fsrc("cons.tp"), "只作對照，不進模型；低／高＝頁面最低／最高目標價", IV + "；賣方有維持客戶關係與評等立場的誘因")
sec("H. 情境專屬輸入（A 樂觀＝AI 效率高、侵蝕小；B 基準；C 保守）；分化依據＝AI 工具節省研發費的強度與 AI 供給增加造成的軟體單價與注意力侵蝕")
for s_, vals_ in (("ai_dev", (0.02, 0.005, 0.0)), ("aier", (0.0, 0.005, 0.015)), ("ai_att", (0.0, 0.005, 0.02))):
    for L, v in zip("ABC", vals_):
        nm = {"ai_dev": "AI 工具對研發費的年節省率（FY2028 起，每年複利）", "aier": "AI 生成內容供給增加造成的每本軟體營收年侵蝕（FY2028 起）", "ai_att": "AI 供給增加造成注意力分流：軟體本數年減（FY2028 起，每年複利）"}[s_]
        ev = {"ai_dev": "公司對生成式 AI 於遊戲內容持審慎態度（" + fsrc("ai.policy") + "）；開發端效率幅度未揭露，三情境為假設，基準低於 Capcom 樣板",
              "aier": "AI 生成素材降低進入門檻、供給增加；任天堂以第一方 IP 為主，侵蝕來自外部供給，幅度無證據", "ai_att": "同上；注意力分流以軟體本數年減表示，幅度無證據"}[s_]
        inp(f"{s_}_{L}", nm + f"（情境 {L}）", "比率", None, v, None, "Assumed", ev, "分化依據：A 樂觀（AI 效率高、供給侵蝕低）、C 保守")
SCN = [("scn_aidev", "AI 工具年節省率（研發費）", "ai_dev"), ("scn_aier", "AI 供給造成每本軟體營收年侵蝕", "aier"), ("scn_aiatt", "AI 供給造成注意力分流", "ai_att"), ("scn_w", "情境權重", "tp_w")]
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
PL["A1"] = "PL — 三情境損益（¥B；日本會計準則財報口徑；會計年度 3 月制，FY2027＝2026-04～2027-03）。命題＝硬體（Switch 2／Switch 台數 × 單價；世代循環）＋軟體（平均安裝基數 × 每台購買本數 × 每本營收）＋IP 相關收入；AI 為次要變數（開發成本、內容供給）。"
PL["A2"] = "AI 淨效果（營業利益 ¥B）＝研發費節省 − (每本營收侵蝕＋注意力分流損失營收)×(1−軟體成本率−廣告費率) − 推論成本；推論成本＝員工 × 每人任務數 × 每任務 token × token 市價（Tokenomics 快照）。FY2027E＝上半期實績進單位與損益，下半期為估。"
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
def block(s):
    R[s] = {}
    PL.cell(nr(), 1, f"情境 {s}").font = BOLD
    P = lambda k, y: ref(s, k, y)
    pv = lambda k, y: ref(s, k, y - 1)
    h26 = lambda f: (lambda y: f(y) if y == 2026 else None)
    row(s, "tt", "距 FY2027 年數", "年", lambda y: y - 2027, fmt="0")
    # --- 世代循環：硬體台數 ---
    row(s, "u2", "Switch 2 硬體 sell-in（2025-06 發售）", "百萬台", lambda y: ("=s2_h1*(1+s2_h2r)" if y == 2027 else (f"={pv('u2', y)}*(1+s2_g28)" if y == 2028 else (f"={pv('u2', y)}*(1+s2_g29)" if y == 2029 else f"={pv('u2', y)}*(1-s2_dec)"))), hist=h26(lambda y: f"={HC('u2hw', y)}"), fmt="#,##0.00")
    row(s, "u1", "Switch 硬體 sell-in", "百萬台", lambda y: ("=s1_h1*(1+s1_h2r)" if y == 2027 else f"={pv('u1', y)}*(1-s1_dec)"), hist=lambda y: f"={HC('u1hw', y)}", fmt="#,##0.00")
    row(s, "b2", "Switch 2 硬體累計 sell-in（期末）", "百萬台", lambda y: f"={pv('b2', y)}+{P('u2', y)}", hist=h26(lambda y: "=b2_26"), fmt="#,##0.00")
    row(s, "b1", "Switch 硬體累計 sell-in（期末）", "百萬台", lambda y: f"={pv('b1', y)}+{P('u1', y)}", hist=h26(lambda y: "=b1_26"), fmt="#,##0.00")
    row(s, "fxf", "匯率傳導係數（1＋海外占比×(fx÷上半期平均−1)）", "倍", lambda y: "=1+os*(fx/fx_ref-1)", hist=lambda y: 1, fmt="0.000")
    row(s, "aia", "AI 注意力分流累計係數 (1−ai_att)^年數", "倍", lambda y: f"=(1-ai_att_{s})^{P('tt', y)}", hist=lambda y: 1, fmt="0.000")
    row(s, "eri", "AI 供給每本營收侵蝕累計係數 (1−aier)^年數", "倍", lambda y: f"=(1-aier_{s})^{P('tt', y)}", hist=lambda y: 1, fmt="0.000")
    # --- 軟體本數：平均安裝基數 × 每台購買本數 ---
    row(s, "att2", "Switch 2 每台年購買本數（軟體 ÷ 平均安裝基數；AI 分流前）", "本/台", lambda y: (f"=(s2sw_h1+att2_h1*h2s*(s2_base_sep+{P('b2', y)})/2)/(({pv('b2', y)}+{P('b2', y)})/2)" if y == 2027 else f"={pv('att2', y)}*(1-att_dec)"), fmt="0.000")
    row(s, "att1", "Switch 每台年購買本數（軟體 ÷ 平均安裝基數；AI 分流前）", "本/台", lambda y: (f"=s1sw_h1*(1+s1sw_h2r)/(({pv('b1', y)}+{P('b1', y)})/2)" if y == 2027 else f"={pv('att1', y)}*(1-att1_dec)"), fmt="0.000")
    row(s, "sw2", "Switch 2 軟體 sell-in", "百萬本", lambda y: (f"=s2sw_h1+att2_h1*h2s*(s2_base_sep+{P('b2', y)})/2" if y == 2027 else f"={P('att2', y)}*({pv('b2', y)}+{P('b2', y)})/2*{P('aia', y)}"), hist=h26(lambda y: f"={HC('u2sw', y)}"), fmt="#,##0.00")
    row(s, "sw1", "Switch 軟體 sell-in", "百萬本", lambda y: ("=s1sw_h1*(1+s1sw_h2r)" if y == 2027 else f"={P('att1', y)}*({pv('b1', y)}+{P('b1', y)})/2*{P('aia', y)}"), hist=lambda y: f"={HC('u1sw', y)}", fmt="#,##0.00")
    row(s, "swu", "軟體本數合計", "百萬本", lambda y: f"={P('sw2', y)}+{P('sw1', y)}", hist=lambda y: (f"={HC('u1sw', y)}+{HC('u2sw', y)}" if y == 2026 else f"={HC('u1sw', y)}"), fmt="#,##0.00", bold=True)
    # --- 硬體單價與營收 ---
    row(s, "p2", "Switch 2 硬體單價（FY2027 為下半期水準）", "千日圓", lambda y: ("=asp2_h1*(1+s2_pr)*" + P("fxf", y) if y == 2027 else f"={pv('p2', y)}*(1+s2_pa)"), fmt="#,##0.0")
    row(s, "p1", "Switch 硬體單價", "千日圓", lambda y: f"=asp_s1*{P('fxf', y)}", fmt="#,##0.0")
    row(s, "hw2", "Switch 2 硬體營收（分不出來：公司不揭露各機型營收；單價拆分為 Assumed）", "¥B", lambda y: (f"=s2_h1*asp2_h1+({P('u2', y)}-s2_h1)*{P('p2', y)}" if y == 2027 else f"={P('u2', y)}*{P('p2', y)}"))
    row(s, "hw1", "Switch 硬體營收", "¥B", lambda y: (f"=s1_h1*asp_s1+({P('u1', y)}-s1_h1)*{P('p1', y)}" if y == 2027 else f"={P('u1', y)}*{P('p1', y)}"))
    row(s, "hw", "硬體營收", "¥B", lambda y: f"={P('hw2', y)}+{P('hw1', y)}", hist=lambda y: f"={HC('hw', y)}", bold=True)
    row(s, "rpu", "每本軟體營收（含第一方全額、第三方權利金、數位與追加內容、NSO；FY2027 為下半期水準）", "日圓/本", lambda y: ("=rpu_h1*rpu_h2s*" + P("fxf", y) if y == 2027 else f"={ref(s, 'rpu', 2027)}*(1+pi)^{P('tt', y)}*{P('eri', y)}"), hist=lambda y: f"={HC('sw', y)}*1000/{P('swu', y)}", fmt="#,##0")
    row(s, "sw", "軟體營收", "¥B", lambda y: (f"=sw_h1+({P('swu', y)}-s2sw_h1-s1sw_h1)*{P('rpu', y)}/1000" if y == 2027 else f"={P('swu', y)}*{P('rpu', y)}/1000"), hist=lambda y: f"={HC('sw', y)}", bold=True)
    row(s, "ip", "IP related income, etc.（電影、權利金、周邊、手遊內容等）", "¥B", lambda y: ("=ip_h1+ip_h2" if y == 2027 else ("=ip_28" if y == 2028 else f"={pv('ip', y)}*(1+g_ip)")), hist=lambda y: f"={HC('ip', y)}", bold=True)
    # 官方分部與命題子列（公司只有單一應報導部門；官方銷售類別兩類）
    row(s, "r_plat", "Dedicated video game platform", "¥B", lambda y: f"={P('hw', y)}+{P('sw', y)}", hist=lambda y: f"={HC('plat', y)}", bold=True)
    row(s, "v_hw", "硬體（命題子列；由硬體占比推得）｜Dedicated video game platform", "¥B", lambda y: f"={P('hw', y)}", hist=lambda y: f"={HC('hw', y)}")
    row(s, "v_sw", "軟體（命題子列；由硬體占比推得）｜Dedicated video game platform", "¥B", lambda y: f"={P('sw', y)}", hist=lambda y: f"={HC('sw', y)}")
    row(s, "r_ip", "IP related income, etc.", "¥B", lambda y: f"={P('ip', y)}", hist=lambda y: f"={HC('ip', y)}", bold=True)
    segsum = lambda y: f"={P('r_plat', y)}+{P('r_ip', y)}"
    row(s, "rev", "合併營收", "¥B", segsum, hist=segsum, bold=True)
    row(s, "chk1", "核對：分部合計 − 公司合併營收（歷史；IP 類別以合併營收減 platform 推得，故恆為 0）", "¥B", None, hist=lambda y: f"={P('rev', y)}-{HC('rev', y)}", fmt="0.000")
    row(s, "chk2", "核對：命題子列合計 − 分部", "¥B", lambda y: f"=ABS({P('v_hw', y)}+{P('v_sw', y)}-{P('r_plat', y)})", hist=lambda y: f"=ABS({P('v_hw', y)}+{P('v_sw', y)}-{P('r_plat', y)})", fmt="0.000")
    # --- 成本側 ---
    row(s, "emp", "連結員工數（推論成本基數）", "人", lambda y: f"={pv('emp', y)}*(1+emp_g)", hist=lambda y: f"={HC('emp', y)}", fmt="#,##0")
    row(s, "rd0", "研發費（AI 節省前）", "¥B", lambda y: ("=rd_h1*(1+rd_h2r)" if y == 2027 else f"={pv('rd0', y)}*(1+rd_g)"), hist=lambda y: f"={HC('rd', y)}")
    row(s, "aif", "AI 節省累計係數 (1−ai_dev)^年數", "倍", lambda y: f"=(1-ai_dev_{s})^{P('tt', y)}", hist=lambda y: 1, fmt="0.000")
    row(s, "rd", "研發費（AI 節省後）", "¥B", lambda y: f"={P('rd0', y)}*{P('aif', y)}", hist=lambda y: f"={HC('rd', y)}", bold=True)
    row(s, "ad", "廣告費", "¥B", lambda y: (f"=ad_h1+ad_h2_r*({P('rev', y)}-h1_rev)" if y == 2027 else f"=ad_r*{P('rev', y)}"), hist=lambda y: f"={HC('ad', y)}")
    row(s, "oth", "其他銷管費", "¥B", lambda y: ("=oth_h1*(1+oth_h2r)" if y == 2027 else f"={pv('oth', y)}*(1+oth_g)"), hist=lambda y: f"={HC('sga', y)}-{HC('rd', y)}-{HC('ad', y)}")
    row(s, "sav", "AI 研發費節省（增量；無 AI 對照路徑 − 實際）", "¥B", lambda y: f"={P('rd0', y)}-{P('rd', y)}")
    row(s, "ero", "AI 供給每本營收侵蝕損失營收", "¥B", lambda y: f"={P('sw', y)}*(1/{P('eri', y)}-1)")
    row(s, "att", "AI 供給注意力分流損失營收（軟體本數差 × 每本營收）", "¥B", lambda y: f"={P('swu', y)}*(1/{P('aia', y)}-1)*{P('rpu', y)}/1000")
    row(s, "inf", "AI 推論成本（員工 AI 工具）", "¥B", lambda y: f"={P('emp', y)}*tpd*chat_tok*tok_mult*ptok/1000000*fx/1000000000", fmt="#,##0.0000")
    row(s, "ain", "AI 淨效果（營業利益；節省 − 侵蝕×(1−軟體成本率−廣告費率) − 推論成本）", "¥B", lambda y: f"={P('sav', y)}-({P('ero', y)}+{P('att', y)})*(1-sc-ad_r)-{P('inf', y)}", bold=True)
    row(s, "inf_r", "推論成本占營業成本", "比率", lambda y: None, fmt="0.000%")
    row(s, "cogs", "營業成本", "¥B", lambda y: (f"=h1_cogs+(hc+hwx_27)*({P('hw', y)}-hw_h1)+sc*({P('sw', y)}-sw_h1)+ic*({P('ip', y)}-ip_h1)+{P('inf', y)}" if y == 2027 else f"=(hc+hwx_28)*{P('hw', y)}+sc*{P('sw', y)}+ic*{P('ip', y)}+{P('inf', y)}"), hist=lambda y: f"={HC('cogs', y)}")
    row(s, "gp", "毛利", "¥B", lambda y: f"={P('rev', y)}-{P('cogs', y)}", hist=lambda y: f"={P('rev', y)}-{P('cogs', y)}")
    row(s, "opx", "營業費用（銷管費：研發＋廣告＋其他）", "¥B", lambda y: f"={P('rd', y)}+{P('ad', y)}+{P('oth', y)}", hist=lambda y: f"={HC('sga', y)}")
    row(s, "oi", "營業利益", "¥B", lambda y: f"={P('gp', y)}-{P('opx', y)}", hist=lambda y: f"={HC('oi', y)}", bold=True)
    row(s, "non", "營業外收支淨額", "¥B", lambda y: ("=h1_non+nonop_h2" if y == 2027 else "=nonop"), hist=lambda y: f"={HC('pti', y)}-{HC('oi', y)}")
    row(s, "pti", "稅前利益", "¥B", lambda y: f"={P('oi', y)}+{P('non', y)}", hist=lambda y: f"={HC('pti', y)}")
    row(s, "tax", "所得稅（含非控制權益，微小）", "¥B", lambda y: f"={P('pti', y)}*te", hist=lambda y: f"={HC('pti', y)}-{HC('ni', y)}")
    row(s, "ni", "歸屬母公司淨利", "¥B", lambda y: f"={P('pti', y)}-{P('tax', y)}", hist=lambda y: f"={HC('ni', y)}", bold=True)
    row(s, "sh", "流通股數（年底）", "百萬股", lambda y: ("=sh_now-bb*0.5/px" if y == 2027 else f"={pv('sh', y)}-bb/(px*1.05^{P('tt', y)})"), fmt="#,##0.00")
    PL[f"F{R[s]['sh']}"] = "=sh_now"
    row(s, "eps", "EPS（日圓）", "日圓", lambda y: f"={P('ni', y)}*1000/(({pv('sh', y)}+{P('sh', y)})/2)", hist=lambda y: (f"={HC('eps', y)}" if y >= 2023 else None), fmt="#,##0.0")
    row(s, "dps", "每股股利（日圓）", "日圓", lambda y: f"=payout*{P('eps', y)}", fmt="#,##0.0")
    row(s, "div", "股利支出", "¥B", lambda y: f"={P('dps', y)}*(({pv('sh', y)}+{P('sh', y)})/2)/1000")
    row(s, "nwc", "營運資金（應收＋存貨−應付；占營收比例 × 營收）", "¥B", lambda y: f"=nwc_pct*{P('rev', y)}", hist=h26(lambda y: "=nwc_26"))
    row(s, "dnwc", "營運資金增加", "¥B", lambda y: (f"={P('nwc', y)}-nwc_26" if y == 2027 else f"={P('nwc', y)}-{pv('nwc', y)}"))
    fcfx = lambda y, s=s: f"(dan_r-capex_r)*{ref(s, 'rev', y)}-{ref(s, 'dnwc', y)}"
    row(s, "fcf", "自由現金流（淨利＋折舊攤銷 − 資本支出 − 營運資金增加）", "¥B", lambda y: f"={P('ni', y)}+{fcfx(y)}")
    row(s, "fcfd", "自由現金流扣股利", "¥B", lambda y: f"={P('fcf', y)}-{P('div', y)}", bold=True)
    row(s, "nopat", "NOPAT（營業利益扣未計股票薪酬後 ×(1−稅率)）", "¥B", lambda y: f"=({P('oi', y)}-sbc_r*{P('rev', y)})-MAX(0,{P('oi', y)}-sbc_r*{P('rev', y)})*te")
    row(s, "fcff", "FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加）", "¥B", lambda y: f"={P('nopat', y)}+{fcfx(y)}", bold=True)
    only27 = lambda f: (lambda y: f if y == 2027 else None)
    row(s, "h2rev", "FY2027 下半期營收（評價日後；全年模型值減上半期實績）", "¥B", only27(f"={P('rev', 2027)}-h1_rev"))
    row(s, "h2oi", "FY2027 下半期營業利益（全年模型值減上半期實績）", "¥B", only27(f"={P('oi', 2027)}-h1_oi"))
    row(s, "h2nopat", "FY2027 下半期 NOPAT（(營業利益−未計股票薪酬)×(1−稅率)）", "¥B", only27(f"=({P('h2oi', 2027)}-sbc_r*{P('h2rev', 2027)})-MAX(0,{P('h2oi', 2027)}-sbc_r*{P('h2rev', 2027)})*te"))
    row(s, "h2dnwc", "FY2027 下半期營運資金增加（FY2027 年底模型值減 2026-09-30 實績；為負＝存貨回落釋出現金）", "¥B", only27(f"={P('nwc', 2027)}-nwc_sep"))
    row(s, "h2fcff", "FY2027 下半期 FCFF（DCF 評價日後第一欄；折舊與資本支出按下半期營收，營運資金按 2026-09-30 到年底的變動）", "¥B",
        only27(f"={P('h2nopat', 2027)}+(dan_r-capex_r)*{P('h2rev', 2027)}-{P('h2dnwc', 2027)}"), bold=True)
    for y in FC: PL[f"{cl(y)}{R[s]['inf_r']}"] = f"={P('inf', y)}/{P('cogs', y)}"; PL[f"{cl(y)}{R[s]['inf_r']}"].number_format = "0.000%"
    cur[0] += 1
for s in "ABC": block(s)
PL.cell(cur[0], 1, "標準損益表（情境 B 基準；日本會計準則，財報口徑；歷史 EPS 為基本 EPS，已按 2022-10-01 一拆十調整）").font = BOLD; cur[0] += 1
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
isr("non", "其他收入（淨額；營業外）", "¥B", lambda y: f"={pb('non', y)}")
isr("pti", "稅前利益", "¥B", lambda y: f"={pb('pti', y)}")
isr("tax", "所得稅（含非控制權益）", "¥B", lambda y: f"={pb('tax', y)}")
isr("ni", "稅後淨利（歸屬母公司）", "¥B", lambda y: f"={pb('ni', y)}")
isr("nm", "淨利率", "比率", lambda y: f"={pb('ni', y)}/{pb('rev', y)}", "0.0%")
isr("eps", "EPS（日圓；預測為完全稀釋口徑，無稀釋證券）", "日圓", lambda y: f"={pb('eps', y)}")
PL.cell(cur[0], 1, "比率區").font = BOLD; IX["ratio"] = cur[0]; cur[0] += 1
isr("niy", "淨利年增率", "比率", lambda y: (f"={pb('ni', y)}/{pb('ni', y - 1)}-1" if y > 2023 else f"={pb('ni', 2023)}/{HC('ni', 2022)}-1"), "0.0%")
cur[0] += 1
PL.cell(cur[0], 1, "分部加總與核對（三情境取絕對值最大者，應為 0）").font = BOLD; cur[0] += 1
CK1 = cur[0]; CK2 = cur[0] + 1
for rr, lab, k in ((CK1, "檢查：分部合計 − 合併營收", "chk1"), (CK2, "檢查：命題子列合計 − 分部", "chk2")):
    PL.cell(rr, 1, lab); PL.cell(rr, 2, "¥B")
    for y in YRS:
        if k == "chk1" and y >= 2027: PL[f"{cl(y)}{rr}"] = 0
        else: PL[f"{cl(y)}{rr}"] = "=MAX(" + ",".join(f"ABS({ref(s, k, y)})" for s in "ABC") + ")"
        PL[f"{cl(y)}{rr}"].number_format = "0.000"
cur[0] += 3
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
CF.cell(GATE + 6, 1, "最低年末現金：不適用（無借款；基準不模擬現金餘額，現金 cash_0 為評價日值）；期間最大單年新增舉債：無")
CF.column_dimensions["A"].width = 70
# ================= Val =================
VR = {}; vcur = [4]
VA["A1"] = "Val — 估值：DCF（FCFF，明確期到 FY2032，評價日 2026-09-30，期中折現）與 Comparable（同業 P/S 中位 × rel_mult × 目標日 TTM 營收，G6 主腿）各半；三情境依 In 頁權重加權。金額 ¥B，每股日圓。"
VA["A2"] = "目標時點＝股價基準日＋12 個月；DCF 值由評價日以股權成本推到目標時點並扣期間內除息股利；上檔空間為持有期間（現價日起 12 個月）價差，不是年化報酬。"
VA["A3"] = "三情境差異只在 AI 工具節省研發費、每本營收侵蝕與注意力分流；DCF 與 Comparable 落差分解見下方。企業價值 ≤ 0 時每股價值以企業價值下限 0 計（G9），原始讀數照列。"
hdr(VA, 4, ["項目", "情境 A／數值", "情境 B", "情境 C", "說明"]); vcur[0] = 5
def vr(key, label, b=None, c=None, d=None, fmt="#,##0.00", note=""):
    rr = vcur[0]; vcur[0] += 1; VR[key] = rr; VA.cell(rr, 1, label)
    for col, v in zip((2, 3, 4), (b, c, d)):
        if v is not None: VA.cell(rr, col, v).number_format = fmt
    if note: VA.cell(rr, 5, note)
    return rr
def v3(f, fmt="#,##0.00"): return [f(s) for s in "ABC"]
CC = lambda s: "BCD"["ABC".index(s)]
vr("rf", "無風險利率 rf", "=rf", fmt="0.00%", note=f"日本 10 年期公債 {PXR['date']}（財務省；逾期與否見 README 市場資料日期）；讀 market_params_{PX.DATE}.json")
vr("ke", "股權成本 ke＝rf＋β×ERP", "=rf+beta*erp", fmt="0.00%")
vr("wacc", "WACC（無借款，權重全為股權；含 wacc_adj）", "=B%d+wacc_adj" % VR["ke"], fmt="0.00%", note="kd 不適用：無借款、無社債；租賃 7.512 十億日圓（2026-03-31，有價證券報告書；見 In）")
vr("ronic", "RONIC（＝WACC，新投資價值中性）", "=B%d" % VR["wacc"], fmt="0.00%")
vr("stub", "評價日到 FY2027 年底（2027-03-31）的年數", "=(DATE(2027,3,31)-val_date)/365", fmt="0.000")
vr("ytp", "評價日到目標時點的年數", "=(tp_date-val_date)/365", fmt="0.000")
W_, KE, ST, YT, G = f"$B${VR['wacc']}", f"$B${VR['ke']}", f"$B${VR['stub']}", f"$B${VR['ytp']}", "g_tv"
def pvx(s):
    t = [f"PL!{ref(s, 'h2fcff', 2027)}/(1+{W_})^({ST}/2)"]
    for y in range(2028, 2033): t.append(f"PL!{ref(s, 'fcff', y)}/(1+{W_})^({ST}+{y - 2028}+0.5)")
    return "=" + "+".join(t)
vr("pvx", "明確期 FCFF 現值（評價日後到 FY2027 年底＝下半期單獨一欄，用模型下半期損益；FY2028 起整年）", *v3(pvx), fmt="#,##0.0", note="DCF 規格第 1 節：評價日後未滿一年的期間單獨一欄；下半期 FCFF＝PL 頁 h2fcff（全年模型值減上半期實績，不用全年×年數比例；上半期異常強，比例分配會高估下半期）；期中折現")
vr("tvb", "終值基準 NOPAT（tv_cyc＝1：FY2028–FY2032 平均，基準；0：只用 FY2032，Sens 對照）", *v3(lambda s: f"=IF(tv_cyc=1,AVERAGE(PL!{cl(2028)}{R[s]['nopat']}:{cl(2032)}{R[s]['nopat']}),PL!{ref(s, 'nopat', 2032)})"), fmt="#,##0.0", note="FY2032 是世代末段，單年利益不代表長期水準，v0.2 起取五年平均；換代要補的營運資金未扣")
vr("tv", "終值 FY2033 NOPAT×(1−g÷RONIC)÷(WACC−g)", *v3(lambda s: f"=IF(tv_alt=1,PL!{ref(s, 'fcff', 2032)}*(1+{G})/({W_}-{G}),{CC(s)}{VR['tvb']}*(1+{G})*(1-{G}/$B${VR['ronic']})/({W_}-{G}))"), fmt="#,##0.0")
vr("pvtv", "終值現值", *v3(lambda s: f"={CC(s)}{VR['tv']}/(1+{W_})^({ST}+5)"), fmt="#,##0.0")
vr("ev", "企業價值 EV（原始讀數）", *v3(lambda s: f"={CC(s)}{VR['pvx']}+{CC(s)}{VR['pvtv']}"), fmt="#,##0.0")
vr("evu", "企業價值（下限 0；G9）", *v3(lambda s: f"=MAX(0,{CC(s)}{VR['ev']})"), fmt="#,##0.0", note="原則第 56 條：情境 EV ≤ 0 時以 0 計；本模型三情境原始讀數皆為正時與上列相同")
vr("tvsh", "終值占 EV", *v3(lambda s: f'=IF({CC(s)}{VR["ev"]}>0,{CC(s)}{VR["pvtv"]}/{CC(s)}{VR["ev"]},"N/M")'), fmt="0.0%", note="分母≤0 顯示 N/M")
vr("eq", "股權價值＝EV（下限 0）＋現金＋投資有價證券 − 租賃 − 借款 − 非控制權益 − 未付中間股利", *v3(lambda s: f"={CC(s)}{VR['evu']}+cash_0+sec_0+inv_v-fin_lease-debt_0-mi_0-div_pay"), fmt="#,##0.0")
vr("ps0", "DCF 每股價值（評價日；÷現流通股）", *v3(lambda s: f"={CC(s)}{VR['eq']}*1000/sh_now"), fmt="#,##0")
vr("dcf", "DCF 目標價（推到目標時點、扣期間內除息股利）", *v3(lambda s: f"=MAX(0,{CC(s)}{VR['ps0']}*(1+{KE})^{YT}-(PL!{ref(s, 'dps', 2027)}-div_int)-PL!{ref(s, 'dps', 2028)}/2)"), fmt="#,##0", note="期間內除息：FY2027 期末股利（全年減中間 76）、FY2028 中間股利（以全年一半估）")
vr("pm", "Comparable 倍數：同業 P/S 中位數（七家；TTM；價格日皆 " + PXDS + "，逾期 " + str(PPG["n_stale"]) + " 家）×相對倍數 rel_mult（cm_adj）", "=ps_med*cm_adj", fmt="0.00", note="P/S 為股權口徑（不加淨現金、不扣債務；市值已只含歸屬股東部分，非控制權益不再扣）；與 PS／PSG 相對值同口徑（G6）")
vr("f_ttm", "TTM 權重 f（目標時點 TTM 中 FY2028 的占比＝(目標時點−2027-03-31)÷365）", "=(tp_date-DATE(2027,3,31))/365", fmt="0.000")
vr("ttm", "目標時點 TTM 營收（FY2027E 與 FY2028E 依日數加權；目標時點＝tp_date）", *v3(lambda s: f"=(1-$B${VR['f_ttm']})*PL!{ref(s, 'rev', 2027)}+$B${VR['f_ttm']}*PL!{ref(s, 'rev', 2028)}"), fmt="#,##0.0", note="¥B；相鄰會計年度依日數加權（G7 第 4 條）")
vr("evc", "Comparable 股權價值＝P/S 倍數×目標時點 TTM 營收（市值口徑，不扣非控制權益）", *v3(lambda s: f"=$B${VR['pm']}*{CC(s)}{VR['ttm']}"), fmt="#,##0.0")
vr("comp", "Comparable 目標價（股權價值 ÷ 評價日基本流通股數 sh_now；同業 P/S 也用基本股數）", *v3(lambda s: f"={CC(s)}{VR['evc']}*1000/sh_now"), fmt="#,##0")
vr("tps", "各情境加權目標價（w_dcf×DCF＋(1−w_dcf)×Comparable）", *v3(lambda s: f"=w_dcf*{CC(s)}{VR['dcf']}+(1-w_dcf)*{CC(s)}{VR['comp']}"), fmt="#,##0")
vr("wts", "情境權重 A／B／C", "=tp_wA", "=tp_wB", "=tp_wC", fmt="0%")
SP = lambda k: "=SUMPRODUCT(B%d:D%d,B%d:D%d)" % (VR[k], VR[k], VR["wts"], VR["wts"])
vr("tpdcf", "DCF 目標價（情境加權）", SP("dcf"), fmt="#,##0")
vr("tpcomp", "Comparable 目標價（情境加權）", SP("comp"), fmt="#,##0")
vr("tp", "加權目標價（DCF 與 Comparable 加權；目標時點 12 個月）", SP("tps"), fmt="#,##0")
vr("cons", "市場共識目標價（27 家平均；S&P Global 經 stockanalysis，頁面 2026-09-26，早於上半期決算）", "=cons_tp", fmt="#,##0")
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
    k = _SJ.get("kreq", {}); ps = _SJ.get("rel_ps_only|高", {}).get("tp"); pg = _SJ.get("rel_psg_ref|低", {}).get("tp")
    if not k: return ""
    g = lambda v, f: ("—" if v is None else f % v)
    return ("成立條件（Sens 反解）：目標價＝現價需 Switch 2 FY2028 年增 s2_g28 ≈ " + g(k["s2_g28"].get("px"), "%.1f%%".replace("%.1f%%", "%.3f")) + "（基準 +10%）、軟體每本營收年變動 pi ≈ " + g(k["pi"].get("px"), "%.3f") + "（基準 0）或日圓兌美元 fx ≈ " + g(k["fx"].get("px"), "%.1f") + "；評等降一級邊界（目標價＝0.75×現價）所需 s2_g28 ≈ " + g(k["s2_g28"].get("down"), "%.3f") + "；rel_mult＝PS 讀數時加權目標價 " + (f"{ps:,.0f}" if ps else "—") + "、rel_mult＝PSG 參考讀數（有效點不足，僅參考）時 " + (f"{pg:,.0f}" if pg else "—") + "。")
COND = _cond()
# 並列結果：Comparable 對相對倍數為線性，換一個相對倍數只要按比例縮放；欄位＝加權目標價／上檔空間／評等
for _k, _lab, _x in (("alt_cur", "並列：相對倍數用本公司現行值（ps_cp ÷ ps_med）", "ps_cp/ps_med"),):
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
vr("gap_nc", "  淨現金項：DCF 股權價值加淨現金（現金＋投資有價證券−租賃−借款−非控制權益−未付中間股利），P/S 主腿不加；＝淨現金÷評價日股數", "=(cash_0+sec_0+inv_v-fin_lease-debt_0-mi_0-div_pay)*1000/sh_now", fmt="#,##0", note="評價日值，未乘 (1+ke)；非控制權益只在 DCF 腿扣")
vr("gap_rr", "  相對倍數重估：Comparable 由現行相對倍數（現行 P/S ÷ 同業中位）回到 rel_mult 所致的 Comparable 目標價變動（情境 B；在落差中以負號計入，即 Comparable 變低、落差變大）", "=(B%d-ps_cp)*%s" % (VR["pm"], KP), fmt="#,##0", note="＝(同業 P/S 中位×rel_mult − 本公司現行 P/S)×目標時點 TTM 營收÷股數")
vr("gap_c", "  分解核對（時點＋倍數＋淨現金−股票薪酬−相對倍數重估−落差，應為 0）", "=B%d+B%d+B%d-B%d-B%d-B%d" % (VR["gap_t"], VR["gap_m"], VR["gap_nc"], VR["gap_s"], VR["gap_rr"], VR["gap"]), fmt="0.000", note="恆等式：落差＝時點＋(EV−Comparable P/S×TTM)÷股數＋淨現金÷股數，其餘項互相抵銷")
vr("cur", f"本公司現行 P/S（{PXDS}）", "=ps_cp", fmt="0.00", note="TTM P/S；與同業 P/S 同一價格日")
vr("rel", "現行倍數 ÷ 同業 P/S 中位數（本公司現行相對值；對照 rel_mult）", "=ps_cp/ps_med", fmt="0.00", note="與 rel_mult（歷史 20 季 PS／PSG 讀數）並列")
vr("stale", "同業倍數日期（逾期標示）", f'="P/S：七家同業皆 {PXDS}（逾期 {PPG["n_stale"]} 家）；TTM 營收季末：任天堂 2026-09-30，Capcom 2026-09-30，Konami 推定 2026-09-30（TTM 疑偏高），Square Enix、Bandai Namco、Koei Tecmo 2026-06-30，Nexon 2026-06-30 附近，Take-Two 口徑與季表不一致（原因未查明）；對照案資料庫季末 {PPG["db_last_quarter"]["q"]}（{PPG["db_last_quarter"]["n_peers"]} 家同業有點，逾期）"', fmt="@")
VA.column_dimensions["A"].width = 80; VA.column_dimensions["E"].width = 80
for c in "BCD": VA.column_dimensions[c].width = 14
vr("comp1", "rel_mult＝1.00（相對倍數不調整）的 Comparable 目標價（情境 A／B／C）", *v3(lambda s: f"=(ps_med*{CC(s)}{VR['ttm']})*1000/sh_now"), fmt="#,##0", note="對照列：不進加權目標價")
vr("tpcomp1", "rel_mult＝1.00 的 Comparable 目標價（情境加權）", SP("comp1"), fmt="#,##0")
vr("tp1", "rel_mult＝1.00 的加權目標價（DCF 與 Comparable 加權）", "=w_dcf*B%d+(1-w_dcf)*B%d" % (VR["tpdcf"], VR["tpcomp1"]), fmt="#,##0")
vr("up1", "rel_mult＝1.00 的加權目標價上檔空間", "=B%d/B%d-1" % (VR["tp1"], VR["px"]), fmt="0.0%")
vr("tv_ebit", "終值自洽檢查（DCF 規格 v1.1；只標示，不擋建置）：終值基準 NOPAT（tvb）是否為正（情境 A／B／C）", *v3(lambda s: f'=IF({CC(s)}{VR["tvb"]}>0,"是","否")'), fmt="@")
vr("tv_rank", "三情境企業價值排序與情境好壞一致（A≥B≥C）", f'=IF(AND(B{VR["ev"]}>=C{VR["ev"]},C{VR["ev"]}>=D{VR["ev"]}),"一致","不一致")', fmt="@")
vr("tv_ratio", "終端年（FY2032）FCFF÷NOPAT（情境 A／B／C；對照 1−g÷RONIC，下一列）", *v3(lambda s: f"=PL!{ref(s, 'fcff', 2032)}/PL!{ref(s, 'nopat', 2032)}"), fmt="0.000", note="本模型無延伸期：明確期最後一年與終值隱含值可不連續，為既有現象")
vr("tv_imp", "永續價值公式隱含的 FCFF÷NOPAT＝1−g÷RONIC", "=1-g_tv/B%d" % VR["ronic"], fmt="0.000")
vr("tv_flag", "終值假設是否自洽", f'=IF(AND(B{VR["tv_ebit"]}="是",C{VR["tv_ebit"]}="是",D{VR["tv_ebit"]}="是",B{VR["tv_rank"]}="一致"),"終值假設自洽（三情境終值基準利益為正、企業價值排序與情境好壞一致）","終值假設不自洽：該情境 DCF 不作估值依據")', fmt="@")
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
rv("evreq", "市場隱含 EV（現價市值折回評價日 − 現金 − 投資有價證券＋租賃＋借款＋非控制權益＋未付中間股利）", f"=(px*sh_now/1000)/(1+Val!$B${VR['ke']})^((px_date-val_date)/365)-cash_0-sec_0-inv_v+fin_lease+debt_0+mi_0+div_pay", "#,##0.0", "¥B；未扣期間股利（略高估隱含 EV 約一次股利）")
rv("c1", "每 1.00 營業利益率的現值（FY2028–FY2032＋終值）", "=" + "+".join(f"PL!{ref('B', 'rev', y)}*(1-te)/{dfa(y)}" for y in range(2028, 2033)) + f"+IF(tv_cyc=1,AVERAGE(PL!{ref('B', 'rev', 2028)}:{ref('B', 'rev', 2032)}),PL!{ref('B', 'rev', 2032)})*(1+g_tv)*(1-te)*(1-g_tv/Val!$B${VR['ronic']})/({W}-g_tv)/(1+{W})^({S_}+5)", "#,##0.0")
rv("pvoi", "模型 FY2028–FY2032 營業利益相關現值（含終值）", "=" + "+".join(f"PL!{ref('B', 'nopat', y)}/{dfa(y)}" for y in range(2028, 2033)) + f"+Val!$C${VR['tvb']}*(1+g_tv)*(1-g_tv/Val!$B${VR['ronic']})/({W}-g_tv)/(1+{W})^({S_}+5)", "#,##0.0")
rv("rest", "其餘現值（FY2027 下半年與折舊、資本支出、營運資金；情境 B 的 EV 減上列）", f"=Val!$C${VR['ev']}-B{4 + 2}", "#,##0.0")
rv("m1", "現價隱含 FY2028–FY2032 統一營業利益率", f"=(B{4}-B{4 + 3})/B{4 + 1}+sbc_r", "0.0%")
rv("m0", "模型情境 B FY2028–FY2032 營收加權營業利益率", "=(" + "+".join(f"PL!{ref('B', 'oi', y)}" for y in range(2028, 2033)) + ")/(" + "+".join(f"PL!{ref('B', 'rev', y)}" for y in range(2028, 2033)) + ")", "0.0%")
rv("gapm", "現價隱含 − 模型（百分點）", f"=(B{4 + 4}-B{4 + 5})*100", "0.0")
rv("mdc", "現價隱含 EV/EBIT（現價 EV ÷ FY2028E 營業利益，情境 B）", f"=(px*sh_now/1000-cash_0-sec_0-inv_v+fin_lease+debt_0+mi_0)/PL!{ref('B', 'oi', 2028)}", "0.00", f"分子分母不同期間時序（市值 {PXDS}、營業利益 FY2028E）")
rv("sum", "摘要（公式組字）", f'="現價 "&TEXT(px,"#,##0")&" 日圓隱含 FY2028–FY2032 營業利益率約 "&TEXT(B{4 + 4},"0.0%")&"，模型情境 B 為 "&TEXT(B{4 + 5},"0.0%")&"（"&IF(B{4 + 4}>B{4 + 5},"現價要求高於模型","現價要求低於模型")&" "&TEXT(ABS(B{4 + 6}),"0.0")&" 個百分點）；FY2027 公司指引營業利益率 {fv('guid.oi27')/fv('guid.rev27')*100:.1f}%（Interested-party，不進模型）。"', "@")
# ================= Recon =================
RC["A1"] = "Recon — 對帳：公司指引、上半期實績、共識（上半期決算前）、分部與單位經濟。比較字樣由公式依數值組字。"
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
rc("r27", "FY2027E 營收（¥B）vs 公司指引", f"={BPL('rev', 2027)}", fv("guid.rev27") / 1000, "=B{r}/C{r}-1", "指引 2026-05-08 發布、2026-11-05 維持或修正（見事實總帳 guid.*）；台數採公司計畫，其餘不向指引收斂；模型營收較高來自匯率（模型 159.29、指引 150 日圓／美元）與 Switch 軟體本數（公司計畫 105 百萬本，上半期已賣 65.73）；指引為 Interested-party", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("o27", "FY2027E 營業利益（¥B）vs 公司指引", f"={BPL('oi', 2027)}", fv("guid.oi27") / 1000, "=B{r}/C{r}-1", "公司指引含下半期零組件（記憶體）成本上升的假設；模型以 hwx_27 另估", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("m27", "FY2027E 營業利益率 vs 公司指引", f"={BPL('oi', 2027)}/{BPL('rev', 2027)}", fv("guid.oi27") / fv("guid.rev27"), "=(B{r}-C{r})*100", "差為百分點", fmts=[None, "0.0%", "0.0%", "0.0"])
rc("n27", "FY2027E 歸屬淨利（¥B）vs 公司指引", f"={BPL('ni', 2027)}", fv("guid.ni27") / 1000, "=B{r}/C{r}-1",
   f'="高於指引的部分：營業利益多 "&TEXT({BPL("oi", 2027)}-{fv("guid.oi27")/1000},"0.0")&"、營業外多 "&TEXT({BPL("non", 2027)}-{(fv("guid.ord27")-fv("guid.oi27"))/1000},"0.0")&"（稅前）。指引全年營業外只有 {(fv("guid.ord27")-fv("guid.oi27"))/1000:.0f}，但上半期已實現 "&TEXT(h1_non,"0.0")&"（權益法收益 60.8、利息 26.7、匯兌損失 7.3），等於指引假設下半期為負；模型假設下半期 "&TEXT(nonop_h2,"0")&"（權益法與利息照上半期、匯兌為 0，Assumed）。營業外不進現金流折現"',
   fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("h2r", "FY2027E 隱含下半期營收（¥B；模型全年減上半期實績）", f"={BPL('rev', 2027)}-h1_rev", "=h_rev26-h1_rev_py", "=B{r}/C{r}-1", "對照＝FY2026 下半期（全年減上半期）；差為年增率", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("h2o", "FY2027E 隱含下半期營業利益（¥B；模型全年減上半期實績）", f"={BPL('oi', 2027)}-h1_oi", f"=Hist!G{HR['oi']}-h1_oi_py", "=B{r}/C{r}-1", "對照＝FY2026 下半期；上半期含關稅退款約 47.8 的一次性（公司說明），下半期不重複", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("h2m", "FY2027E 隱含下半期營業利益率", "=B{p}/B{q}", "=C{p}/C{q}", "=(B{r}-C{r})*100", "對照＝FY2026 下半期；差為百分點", fmts=[None, "0.0%", "0.0%", "0.0"])
rc("c27", "FY2027E 營收 vs 賣方共識（頁面 2026-09-26，上半期決算前，只作歷史對照）", f"={BPL('rev', 2027)}", fv("cons.rev27"), "=B{r}/C{r}-1", "S&P Global 經 stockanalysis；FY2027 EPS 共識 %.2f 日圓（模型 EPS 見 PL）" % fv("cons.eps27"), fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("c28", "FY2028E 營收 vs 賣方共識", f"={BPL('rev', 2028)}", None, None, "未找到：頁面未列 FY2028 營收共識", fmts=[None, "#,##0.0"])
for k in ("r27", "o27", "m27", "n27", "h2r", "h2o", "h2m", "c27", "c28"):
    rr = RCR[k]
    for c in range(1, 5):
        v = RC.cell(rr, c).value
        if isinstance(v, str): RC.cell(rr, c).value = v.replace("{r}", str(rr)).replace("{p}", str(RCR["h2o"])).replace("{q}", str(RCR["h2r"]))
rch("2. 分部（公司只有單一應報導部門；官方銷售類別兩類）：FY2027 上半期實績 vs 模型 FY2027E 隱含下半期", ["類別", "上半期實績（¥B）", "上半期年增", "模型 FY2027E", "隱含下半期（¥B）", "隱含下半期年增", "實績 FY2026", "FY2026 上半期實績（¥B）"])
_p26h = fv("rev.h126") / 1000 - fv("ip.h126")
for k, z, h1v, h1py in (("plat", "Dedicated video game platform", "=plat_h1", round(_p26h, 3)), ("ip", "IP related income, etc.", "=ip_h1", fv("ip.h126"))):
    rr = rc("h1" + k, z, h1v, None, f"=PL!{ref('B', 'r_' + k, 2027)}", None, None, f"={HC(k, 2026)}", h1py, fmts=[None, "#,##0.0", "0.0%", "#,##0.0", "#,##0.0", "0.0%", "#,##0.0", "#,##0.0"])
    RC.cell(rr, 8).font = BLUE
    RC.cell(rr, 3, f"=B{rr}/H{rr}-1").number_format = "0.0%"
    RC.cell(rr, 5, f"=D{rr}-B{rr}").number_format = "#,##0.0"
    RC.cell(rr, 6, f"=E{rr}/(G{rr}-H{rr})-1").number_format = "0.0%"
rc("h1t", "合計", f"=SUM(B{RCR['h1plat']}:B{RCR['h1ip']})", None, f"=SUM(D{RCR['h1plat']}:D{RCR['h1ip']})", f"=SUM(E{RCR['h1plat']}:E{RCR['h1ip']})", None, f"=SUM(G{RCR['h1plat']}:G{RCR['h1ip']})", f"=SUM(H{RCR['h1plat']}:H{RCR['h1ip']})", fmts=[None, "#,##0.0", None, "#,##0.0", "#,##0.0", None, "#,##0.0", "#,##0.0"])
RC.cell(RCR["h1t"], 3, f"=B{RCR['h1t']}/H{RCR['h1t']}-1").number_format = "0.0%"
RC.cell(RCR["h1t"], 6, f"=E{RCR['h1t']}/(G{RCR['h1t']}-H{RCR['h1t']})-1").number_format = "0.0%"
rch("3. 命題單位經濟（硬體台數 × 單價；軟體本數 × 每本營收；FY2026A、FY2027E、FY2030E；情境 A／B／C）", ["項目", "情境 A", "情境 B", "情境 C", "說明"])
S3 = lambda k, y: ["=PL!" + ref(s, k, y) for s in "ABC"]
rc("uu26", "FY2026A 硬體 sell-in 合計（Switch 2＋Switch；百萬台）", "=PL!" + ref("B", "u2", 2026) + "+PL!" + ref("B", "u1", 2026), None, None, "Hist 頁實績（公司揭露）", fmts=[None, "#,##0.00"])
rc("uu27", "FY2027E Switch 2 硬體 sell-in（百萬台；含上半期實績 6.49）", *S3("u2", 2027), "三情境同值：AI 效應自 FY2028 起；基準採公司計畫 16.50（Interested-party）", fmts=[None, "#,##0.00", "#,##0.00", "#,##0.00"])
rc("uu28", "FY2028E Switch 2 硬體 sell-in（百萬台）", *S3("u2", 2028), "世代循環首要承重變數 s2_g28（Assumed）", fmts=[None, "#,##0.00", "#,##0.00", "#,##0.00"])
rc("uu30", "FY2030E Switch 2 硬體 sell-in（百萬台）", *S3("u2", 2030), "FY2029 起年降 s2_dec", fmts=[None, "#,##0.00", "#,##0.00", "#,##0.00"])
rc("uhw30", "FY2030E 硬體營收（¥B）", *S3("hw", 2030), "FY2026A %.1f" % (fv("plat.fy2026") * fv("hwp.fy2026")), fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("uswu30", "FY2030E 軟體本數合計（百萬本；FY2026A 見 PL）", *S3("swu", 2030), "平均安裝基數 × 每台購買本數 × AI 注意力分流", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("urpu30", "FY2030E 每本軟體營收（日圓/本）", *S3("rpu", 2030), "含匯率傳導、定價組合 pi 與 AI 侵蝕", fmts=[None, "#,##0", "#,##0", "#,##0"])
rc("usw30", "FY2030E 軟體營收（¥B）", *S3("sw", 2030), "FY2026A %.1f" % (fv("plat.fy2026") * (1 - fv("hwp.fy2026"))), fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("usav30", "FY2030E AI 研發費節省（增量，¥B）", *S3("sav", 2030), "", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("uero30", "FY2030E 每本營收侵蝕＋注意力分流損失營收（¥B）", *["=PL!" + ref(s, "ero", 2030) + "+PL!" + ref(s, "att", 2030) for s in "ABC"], "AI 供給侵蝕", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("uinf30", "FY2030E 推論成本（¥B）", *S3("inf", 2030), "員工 AI 工具；占營收極小，不重大", fmts=[None, "#,##0.0000", "#,##0.0000", "#,##0.0000"])
rc("uain30", "FY2030E AI 淨效果（營業利益，¥B）", *S3("ain", 2030), "三情境分化（模型輸出，非獨立證據）", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("uinfr", "FY2030E 推論成本占營收", *["=PL!" + ref(s, "inf", 2030) + "/PL!" + ref(s, "rev", 2030) for s in "ABC"], "推論成本占營收", fmts=[None, "0.0000%", "0.0000%", "0.0000%"])
rc("uoi30", "FY2030E 營業利益（¥B）", *S3("oi", 2030), "世代循環下降期", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rcur[0] += 1
RC.cell(rcur[0], 1, "4. 反解（整本重算）：見 Sens 頁下方「反解」區（建置時由敏感度重算寫入）"); RCR["kreq_hint"] = rcur[0]
rcur[0] += 2
rch("5. DCF（股票薪酬加回）對照：只作對照，不進加權目標價", ["項目", "情境 A", "情境 B", "情境 C", "情境加權", "說明"])
rc("sb0", "DCF 每股價值（評價日；現行）", *[f"=Val!{c}{VR['ps0']}" for c in "BCD"], None, "現行 DCF，sbc_r＝0", fmts=[None, "#,##0", "#,##0", "#,##0"])
rc("sb1", "DCF 每股價值（評價日；股票薪酬加回）", *[f"=Val!{c}{VR['ps0s']}" for c in "BCD"], None, "加回現值見 Val 頁；sbc_ab 為 Assumed 近似", fmts=[None, "#,##0", "#,##0", "#,##0"])
rc("sb2", "DCF 目標價（現行）", *[f"=Val!{c}{VR['dcf']}" for c in "BCD"], f"=Val!B{VR['tpdcf']}", "", fmts=[None, "#,##0", "#,##0", "#,##0", "#,##0"])
rc("sb3", "DCF 目標價（股票薪酬加回）", *[f"=Val!{c}{VR['dcfs']}" for c in "BCD"], f"=Val!B{VR['tpdcfs']}", "對照；不進加權目標價", fmts=[None, "#,##0", "#,##0", "#,##0", "#,##0"])
rc("sb4", "加回幅度區間（sbc_ab 低／基準／高：DCF 目標價加回的增加額，線性按 sbc_ab 比例；日圓）", f"=(Val!C{VR['dcfs']}-Val!C{VR['dcf']})*In!D{INR['sbc_ab']}/sbc_ab", f"=Val!C{VR['dcfs']}-Val!C{VR['dcf']}", f"=(Val!C{VR['dcfs']}-Val!C{VR['dcf']})*In!F{INR['sbc_ab']}/sbc_ab", None, "欄 B／C／D＝sbc_ab 低（0）／基準（0.1%）／高（0.3%）；情境 B；DCF 目標價 MAX(0,…) 未觸發時為線性", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("sbs", "摘要（公式組字）", f'="DCF 目標價（股票薪酬加回）"&TEXT(Val!B{VR["tpdcfs"]},"#,##0")&" 日圓，較現行 DCF "&TEXT(Val!B{VR["tpdcf"]},"#,##0")&" 日圓多 "&TEXT(Val!B{VR["sbcd"]},"#,##0.0")&" 日圓；股票薪酬未找到，加回以占營收 "&TEXT(sbc_ab,"0.0%")&" 的 Assumed 近似計；只作對照，不進加權目標價。"')
RC.column_dimensions["A"].width = 70
for c in "BCDEFGH": RC.column_dimensions[c].width = 16
# ================= Sens =================
SENS = json.load(open(A.sens, encoding="utf-8")) if A.sens and os.path.exists(A.sens) else {}
cases = []
for row_ in ROWS:
    if row_[0] == "sec": continue
    key, item, unit, lo, base, hi = row_[:6]
    if key in ("cons_tp", "tp_wA", "tp_wB", "tp_wC", "sbc_ab") or key.endswith(("_A", "_B", "_C")): continue
    for side, v in (("低", lo), ("高", hi)):
        if isinstance(v, (int, float)) and isinstance(row_[4], (int, float, str)) and v != (base if isinstance(base, (int, float)) else None):
            cases.append((key, side, [(key, v)], item))
AIOFF = [(f"{k}_{L}", 0.0) for k in ("ai_dev", "aier", "ai_att") for L in "ABC"] + [("tpd", 0.0)]
_pb_bl = round(0.67 * _pb + 0.33, 4)
_own_rel = PP["own_ps"] / PPG["peer_median_ps"]   # 本公司現行 P/S ÷ 同業中位
EXTRA = [("combo_route", "低", [("ptok", blend("Luna")), ("tok_mult", tm[3])], "聯動：改走便宜模型（token 市價取低、每任務 token 取高）"),
         ("combo_pxcost", "高", [("ptok", blend("Sol")), ("tpd", 6000.0)], "聯動：token 市價高且用量高（價格與用量同向；推論成本仍不重大）"),
         ("peer_ps_db", "低", [("ps_med", PPG["db_last_quarter"]["median"])], "同業 P/S＝資料庫最近一季中位（對照，G7 第 2 條）"),
         ("rel_ps_only", "高", [("cm_adj", RM["ps_reading"])], "相對倍數只用 PS 讀數（＝基準；PSG 有效點不足）"),
         ("rel_psg_ref", "低", [("cm_adj", RM["psg_reading_ref_only"])], "相對倍數取 PSG 參考讀數（有效點 8 < 12，僅參考，不進基準）"),
         ("rel_one", "低", [("cm_adj", 1.0)], "相對倍數＝1.00（不做相對調整）"),
         ("beta_peer_ref", "低", [("beta", _pb_bl)], f"β 對照：同業中位 {_pb:.2f} 做 Blume 調整（{_pb_bl:.3f}；同業中位不是本公司 β 來源，只作對照）"),
         ("combo_rel_h2", "低", [("cm_adj", _own_rel), ("s2_h2r", 1.2)], "兩項不利同時發生：相對倍數用本公司現行值，且 Switch 2 下半期台數只有上半期的 1.2 倍"),
         ("combo_rel_h2_lo", "低", [("cm_adj", _own_rel), ("s2_h2r", 0.9)], "兩項不利同時發生：相對倍數用本公司現行值，且 Switch 2 下半期台數只有上半期的 0.9 倍"),
         ("s2_g28,flat", "低", [("s2_g28", 0.0)], "Switch 2 FY2028 台數持平（不再年增 10%）"),
         ("combo_ai_off", "低", AIOFF, "AI 全關：無研發費節省、無侵蝕與注意力分流、無推論成本（對照）"),
         ("combo_cycle_dn", "低", [("s2_g28", -0.15), ("s2_g29", -0.15), ("s2_dec", 0.25), ("att_dec", 0.28)], "聯動：世代循環偏弱（Switch 2 FY2028、FY2029 各 −15%、之後年降 25%、每台購買本數年降 28%）"),
         ("combo_cycle_up", "高", [("s2_g28", 0.25), ("s2_g29", 0.25), ("s2_dec", 0.08), ("att_dec", 0.10)], "聯動：世代循環偏強（Switch 2 FY2028、FY2029 各 +25%、之後年降 8%、每台購買本數年降 10%）")]
cases += EXTRA
SE["A1"] = "Sens — 敏感度：一次改一個 In 頁輸入（敏感度低／高，整本以 LibreOffice 重算），讀加權目標價。token 市價高案只動成本一邊，標「上界」；聯動案另列。"
SE["A2"] = "豁免：cons_tp 不列：只作對照，不進模型，不影響任何目標價；ai_dev_A 等情境專屬列不列：已由情境 A／B／C 加權涵蓋；sbc_ab 不列：只用於 Val 對照列，不進加權目標價。"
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
SE.cell(rr, 1, "反解（整本重算；支持現價所需值與評等翻轉值；建置時由 sens_nintendo.py 寫入）").font = BOLD; SE_K0 = rr; rr += 1
hdr(SE, rr, ["變數", "支持現價（目標價＝現價）所需值", "基準值", "評等升一級邊界（上檔空間 +25%，目標價＝1.25×現價）所需值", "評等降一級邊界（上檔空間 −25%，目標價＝0.75×現價）所需值"]); rr += 1
KR = SENS.get("kreq", {})
SE_KR = {}
for kk, lab in (("s2_g28", "Switch 2 硬體 FY2028 sell-in 年增"), ("pi", "軟體每本營收年變動（FY2028 起）"), ("fx", "日圓兌美元")):
    SE.cell(rr, 1, lab); SE_KR[kk] = rr
    v = KR.get(kk)
    if v:
        for c, x in zip((2, 4, 5), (v.get("px"), v.get("up"), v.get("down"))):
            if x is not None: SE.cell(rr, c, x).number_format = "0.000"
    SE.cell(rr, 3, f"={kk}"); rr += 1
SE.column_dimensions["A"].width = 70
SE.cell(SE_ST, 4, f'=IF(AND(D{SE_FPR}=D{SE_FPC},ABS(Val!B{VR["tp"]}-D{SE_BASE})<0.5),"CURRENT","STALE")')
# ================= README =================
def T(c, f="#,##0"): return f'TEXT({c},"{f}")'
VB = lambda k: f"Val!B{VR[k]}"
PBR = lambda k, y: f"PL!{ref('B', k, y)}"
RDR = {}; rrd = [1]
def rd(key, text, formula=True):
    r_ = rrd[0]; rrd[0] += 1; RDR[key] = r_
    RD.cell(r_, 1, ("=" + text) if formula else text); return r_
G_REV = fv("guid.rev27") / 1000; G_OI = fv("guid.oi27") / 1000
rd("a1", f'"任天堂（7974）個股模型 {VER}｜build_id {BUILD_ID}｜資料截止日 "&TEXT(data_date,"yyyy-mm-dd")&"｜成品日 {VDATE}｜股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"｜目標時點 "&TEXT(tp_date,"yyyy-mm-dd")&"｜本版未做先驗"')
_tvhi = next(r_ for k_, sd_, r_, _ in SE_ROWS if k_ == "tv_cyc" and sd_ == "低")
rd("tvm", f'"終值方法：終值基準 NOPAT 取 FY2028–FY2032 平均（情境 B 為 FY2032 單年的 "&TEXT(Val!C{VR["tvb"]}/{PBR("nopat", 2032)},"0.0")&" 倍），終值＝基準×(1+g)×(1−g÷RONIC)÷(WACC−g)，占 EV "&TEXT(Val!C{VR["tvsh"]},"0%")&"（情境 B）。理由：FY2032 是 Switch 2 世代末段（營業利益 "&{T(PBR("oi", 2032), "#,##0.0")}&" 十億日圓），把它永續下去等於假設公司再也沒有下一代主機；實際谷底年 FY3/2025 的營業利益仍有 282.6 十億日圓、利益率 24.3%。平均法的代價是假設下一代接得上，且換代初期要補回的營運資金約 83 十億日圓（每股約 29 日圓）沒有扣。只用 FY2032 時加權目標價 "&TEXT(Sens!D{_tvhi},"#,##0")&" 日圓（評等 "&Sens!H{_tvhi}&"；基準 "&TEXT({VB("tp")},"#,##0")&"）。"')
rd("sp", '""')
rd("thesis", '"命題：任天堂是硬體加軟體平台公司，價值首先取決於 Switch 2 世代循環（硬體台數 × 單價、累計安裝基數）與軟體每台購買本數、每本營收（第一方比重、權利金、數位占比）；AI 是次要變數，兩條路：（1）AI 工具降低開發成本（研發費節省），（2）AI 生成內容增加外部軟體供給造成每本營收與注意力的侵蝕。公司對生成式 AI 於遊戲內容持審慎態度，推論成本只在員工 AI 工具，不重大。"')
rd("rec", f'"投資建議："&{VB("rec")}&"（估值評等 "&{VB("vrate")}&"；收支合計 "&{T(VB("gate"), "#,##0.0")}&" 十億日圓，"&{VB("gatej")}&"）。條件式：在 Switch 2 硬體 FY2028 微增、FY2029 持平、之後逐年遞減，軟體每台購買本數逐年遞減，相對倍數取歷史 PS 讀數的前提下成立；Switch 2 硬體跌破基準路徑、或同業 P/S 重估，即失效。"')
for i, t in enumerate(("硬體營收＝Switch 2 台數 × 單價＋Switch 台數 × 單價；台數依世代循環（類比 Switch：發售後前幾年成長、見頂後遞減）；單價含匯率與 2026 年漲價。公司不揭露各機型硬體營收，分不出來，Switch 單價為 Assumed。",
                       "軟體營收＝平均安裝基數 × 每台年購買本數 × 每本營收；每本營收含第一方軟體全額、第三方權利金、數位下載與追加內容、NSO；數位占比與第一方占比的組合變動由 pi 概括（自建命題，待 unit_economics 擴充）。",
                       "公司只有單一應報導部門；官方銷售類別為 Dedicated video game platform 與 IP related income, etc.；硬體、軟體為 platform 之下的命題子列（由公司揭露的硬體占比推得）。",
                       "價值由 DCF 與 Comparable 各半，並看收支關卡；Comparable 用同業 P/S 中位 × 歷史相對倍數；AI 淨效果＝研發費節省 − 每本營收侵蝕 − 注意力分流 − 推論成本，三情境分化，屬次要變數。"), 1):
    rd(f"p{i}", f'"{t}"')
rd("ans1", f'"Q：Switch 2 世代循環與軟體附著率能撐住多久？答：模型情境 B 下 Switch 2 硬體 sell-in FY2027E "&{T(PBR("u2", 2027), "0.0")}&"、FY2028E "&{T(PBR("u2", 2028), "0.0")}&"、FY2030E "&{T(PBR("u2", 2030), "0.0")}&" 百萬台；軟體本數 FY2026A "&{T(PBR("swu", 2026), "0.0")}&" → FY2030E "&{T(PBR("swu", 2030), "0.0")}&" 百萬本；營業利益 FY2026A "&{T(PBR("oi", 2026), "#,##0.0")}&" → FY2030E "&{T(PBR("oi", 2030), "#,##0.0")}&" 十億日圓。模型輸出，非獨立證據；世代循環只有 Switch 一個前代可類比。"')
rd("ans2", f'"Q：AI 淨效果多大？答：FY2030E 情境 A／B／C 的 AI 淨效果（營業利益）為 "&{T("PL!"+ref("A","ain",2030), "#,##0.0")}&"／"&{T("PL!"+ref("B","ain",2030), "#,##0.0")}&"／"&{T("PL!"+ref("C","ain",2030), "#,##0.0")}&" 十億日圓；推論成本僅 "&{T("PL!"+ref("B","inf",2030), "0.000")}&" 十億日圓（占營收 "&{T("PL!"+ref("B","inf",2030)+"/PL!"+ref("B","rev",2030), "0.000%")}&"），不重大；相對世代循環，AI 是次要變數。"')
rd("ans3", f'"Q：現價要求什麼？答："&RevDCF!B{RVR["sum"]}')
rd("o1", f'"1. 營收：FY2027E "&{T(PBR("rev", 2027), "#,##0.0")}&" 十億日圓（公司指引 {G_REV:,.1f}，上半期實績 "&{T("h1_rev", "#,##0.0")}&"），FY2028E "&{T(PBR("rev", 2028), "#,##0.0")}&"，FY2030E "&{T(PBR("rev", 2030), "#,##0.0")}&"（以上為情境 B 模型輸出）。"')
rd("o2", f'"2. 利益率：FY2027E 營業利益 "&{T(PBR("oi", 2027), "#,##0.0")}&" 十億日圓（指引 {G_OI:,.1f}，上半期實績 "&{T("h1_oi", "#,##0.0")}&"，含關稅退款約 47.8 的一次性），營業利益率 "&{T(PBR("oi", 2027)+"/"+PBR("rev", 2027), "0.0%")}&"，FY2030E "&{T(PBR("oi", 2030)+"/"+PBR("rev", 2030), "0.0%")}&"。"')
rd("o3", f'"3. 估值：DCF "&{T(VB("tpdcf"))}&"、Comparable "&{T(VB("tpcomp"))}&"、加權 "&{T(VB("tp"))}&" 日圓；現價 "&{T(VB("px"))}&"（"&TEXT(px_date,"yyyy-mm-dd")&"）；DCF 與 Comparable 落差 "&{T(VB("gap"))}&" 日圓，時點、倍數、淨現金與相對倍數重估可完全分解。"')
rd("o4", f'"4. 收支：FY2027–FY2031 自由現金流扣股利合計 "&{T(VB("gate"), "#,##0.0")}&" 十億日圓，關卡"&{VB("gatej")}&"；無借款，現金與有價證券合計 "&{T("cash_0+sec_0", "#,##0")}&" 十億日圓（約占市值 "&{T("(cash_0+sec_0)/(px*sh_now/1000)", "0%")}&"）。"')
rd("o5", f'"5. 成本側：研發費 FY2026A "&{T(PBR("rd", 2026), "#,##0.0")}&" → FY2030E "&{T(PBR("rd", 2030), "#,##0.0")}&" 十億日圓（情境 B，含 AI 節省）；連結員工 FY2026 末 8,666 人。公司稱對生成式 AI 於遊戲內容持審慎態度，節省幅度為 Assumed。"')
rd("hero", f'"加權目標價 "&{T(VB("tp"))}&" 日圓，上檔空間 "&{T(VB("up"), "+0.0%;-0.0%")}&"（現價 "&{T(VB("px"))}&"，"&TEXT(px_date,"yyyy-mm-dd")&" 收盤）；DCF "&{T(VB("tpdcf"))}&"、Comparable "&{T(VB("tpcomp"))}&"。兩種方法相差很大：結論最依賴相對倍數回到 20 季中位 "&TEXT(cm_adj,"0.00")&"（現行 "&TEXT(ps_cp/ps_med,"0.00")&"），其次是世代循環與終值基準。"')
rd("diag", f'"發布前合理性診斷（G3）：DCF 目標價 ÷ 現價 "&{T(VB("tpdcf")+"/"+VB("px"), "0.00")}&" 倍（"&IF(AND({VB("tpdcf")}/{VB("px")}>=0.25,{VB("tpdcf")}/{VB("px")}<=4),"在 0.25–4 倍內","超出 0.25–4 倍，須診斷")&"）；EV "&IF(Val!C{VR["ev"]}>0,"為正","為負")&"；評等 "&{VB("vrate")}&IF(OR({VB("vrate")}="強力買進",{VB("vrate")}="強力放空"),"，須診斷","，非強力評等")&"；FY2027E 營收較公司指引 "&TEXT({PBR("rev", 2027)}/{G_REV}-1,"+0.0%;-0.0%")&"、營業利益較指引 "&TEXT({PBR("oi", 2027)}/{G_OI}-1,"+0.0%;-0.0%")&"（門檻 10%："&IF(OR(ABS({PBR("rev", 2027)}/{G_REV}-1)>0.1,ABS({PBR("oi", 2027)}/{G_OI}-1)>0.1),"超出，須診斷","未超出")&"）。落差：Comparable "&{T(VB("tpcomp"))}&" 日圓、DCF "&{T(VB("tpdcf"))}&" 日圓、落差 "&{T(VB("gap"))}&" 日圓；Comparable P/S "&{T(VB("pm"), "0.00")}&" 倍（同業中位 "&TEXT(ps_med,"0.00")&" × rel_mult "&TEXT(cm_adj,"0.00")&"）、DCF 隱含 P/S "&{T(VB("mdcf"), "0.00")}&" 倍，WACC "&TEXT({VB("wacc")},"0.0%")&"（日圓名目 rf "&TEXT(rf,"0.00%")&" 加低 Beta "&TEXT(beta,"0.00")&"）。完整診斷見 repo README「G3 合理性診斷」。"')
rd("dist", f'IF({VB("dist")}<5,"評等距最近邊界僅 "&{T(VB("dist"), "0.0")}&" 個百分點（加權目標價再 "&TEXT(IF({VB("up")}<0,0.75*{VB("px")},1.25*{VB("px")})-{VB("tp")},"+#,##0;-#,##0")&" 日圓即翻轉評等）。{COND}","評等距最近邊界 "&{T(VB("dist"), "0.0")}&" 個百分點。")')
rd("drv", '"驅動：硬體營收＝Switch 2 台數 × 單價＋Switch 台數 × 單價（世代循環）；軟體營收＝(平均安裝基數 × 每台購買本數) × 每本營收，AI 注意力分流與每本營收侵蝕自 FY2028 起；IP 相關收入＝上半期實績＋下半期估，之後依估計；合計＝合併營收。成本＝硬體成本率 × 硬體營收＋零組件額外成本＋軟體成本率 × 軟體營收＋IP 成本率 × IP 營收；成本率為 FY2022–FY2026 五年最小平方法（n＝5，Derived）。"')
rd("ver", f'"{VER}（{VDATE}，全市場稽核修正）：終值基準由 FY2032 單年改為 FY2028–FY2032 平均；關聯公司（含 The Pokémon Company）由帳面值改為權益法收益五年平均 × 15 倍；Comparable 不再扣非控制權益；Switch 2 FY2027 台數由自設的 14.3 百萬台改採公司計畫 16.5 百萬台，營收與獲利預測隨之上調。v0.1（2026-12-07，第三批新建）：評價日 2026-09-30（最近可得資產負債表）；現價 {PXDS} 收盤 "&TEXT(px,"#,##0")&" 日圓、rf 日本 10 年期 "&TEXT(rf,"0.000%")&" 皆讀 data/tools/px.py（不寫死）；同業 P/S 讀 peer_ps_{PX.DATE}_nintendo.json（七家，中位 "&TEXT(ps_med,"0.00")&"）；相對倍數讀 relmult_hist 方法 v2（geo_base "&TEXT(cm_adj,"0.00")&"；PSG 有效點 {RM["psg_stats"]["n"]} 低於 12 季門檻，PSG 讀數僅參考，基準＝PS 讀數）；Tokenomics {TKV}（只讀 IF_ 名稱）；財報截至 FY2027 上半期（2026-09-30）；本版未做先驗；不適用：Meta 的算力、自用 AI 讀法 2、Wattonomics、三層協調（任天堂不自建 AI 算力，非 Siliconomics 覆蓋）。"')
rd("rm1", f'"相對倍數與 Comparable 口徑（G6）：rel_mult＝"&TEXT(cm_adj,"0.00")&"（基準＝PS 讀數；來源 relmult_hist/out/nintendo.json，Derived）。Comparable 主腿：同業 P/S 中位 "&TEXT(ps_med,"0.00")&"（七家，"&TEXT(px_date,"yyyy-mm-dd")&" 價格日；對照案資料庫季末中位 "&TEXT(ps_db,"0.00")&"）× rel_mult "&TEXT(cm_adj,"0.00")&" ＝ "&TEXT({VB("pm")},"0.00")&" 倍，乘目標時點 TTM 營收（FY2027E 與 FY2028E 依日數加權）後 ÷ 評價日基本流通股數。本公司現行 P/S "&TEXT(ps_cp,"0.00")&"，為同業中位的 "&TEXT(ps_cp/ps_med,"0.00")&" 倍；市值含約 "&TEXT((cash_0+sec_0)/(px*sh_now/1000),"0%")&" 的現金與有價證券（P/S 不調整）。rel_mult＝1.00（相對倍數不調整）的加權目標價見 Val 頁「rel_mult＝1.00」列。盈餘型倍數（P/E、EV/EBIT）同業資料未取得，未作對照列。"')
rd("rm2", f'"PS 與 PSG 兩讀數：PS 讀數 "&TEXT(rm_ps,"0.00")&"（20 季中位）；PSG 讀數 "&TEXT(rm_psg,"0.00")&"（僅參考：有效點 {RM["psg_stats"]["n"]} 低於門檻 12 季，不進基準）。分歧的原因是成長比：本公司 TTM 營收年增 "&TEXT(rm_gco,"0.0%")&"（含 Switch 2 發售年的基期效應），同業中位 "&TEXT(rm_gpe,"0.0%")&"（取 {RM["growth_ratio"]["quarter"]}，{RM["growth_ratio"]["n_peers"]} 家同業有值），成長比 "&TEXT(rm_gr,"0.00")&"；PSG 相對值中位數 "&TEXT(rm_psgm,"0.00")&" × 成長比 ≈ "&TEXT(rm_psgm*rm_gr,"0.00")&"。因 PSG 有效點不足，基準只用 PS 讀數（geo_base＝PS 讀數）；Sens 另列 PSG 參考案、rel_mult＝1.00 案、20 季最低與最高；用本公司現行相對值 "&TEXT(ps_cp/ps_med,"0.00")&" 時加權目標價 "&TEXT(Val!B{VR["alt_cur"]},"#,##0")&" 日圓（"&Val!D{VR["alt_cur"]}&"）。"')
rd("sp2", '""')
rd("h_md", '"市場資料日期"', formula=True)
rd("md1", f'"現價 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤，經 px.py）；rf {PXR["date"]}（"&IF(NETWORKDAYS(DATE({PXR["date"][:4]},{int(PXR["date"][5:7])},{int(PXR["date"][8:])}),px_date)-1>2,"逾期","未逾期")&"：與價格日相隔超過 2 個交易日者為逾期）；同業 P/S：七家皆 {PXDS}（逾期 {PPG["n_stale"]} 家），TTM 營收季末多為 2026-06-30（Konami 的 TTM 疑偏高，P/S 可能低估，見 README 限制）；匯率 fx 為公司半期平均假設（即期 {PX.fx("USDJPY")["rate"]:.2f}）；共識目標價頁面 2026-09-26（上半期決算前，只作對照）。"')
rd("h_fail", '"主要失效條件"', formula=True)
rd("f1", '"Switch 2 硬體季度 sell-in 低於基準路徑（觀察：公司每季揭露的 Switch 2 累計 sell-in；FY2027 上半期 6.49 百萬台，對 FY2026 上半期 10.36 為 −37%；公司全年計畫 16.50）。"')
rd("f2", '"軟體每台購買本數降幅快於基準（觀察：每季 Switch 2 軟體 sell-in ÷ 平均安裝基數；Switch 同指標 FY2022–26 為 2.45／1.83／1.50／1.06／0.89）。"')
rd("f3", '"硬體毛利率因零組件（記憶體）成本與關稅低於最小平方法基準（觀察：硬體占比 × 營業成本；FY2027 上半期營業成本含關稅退款一次性）。"')
rd("h_risk", '"風險登錄"', formula=True)
RISK_HDR = rrd[0]
for t in (("風險", "是否建模", "理由", "觀察指標"),
          ("Switch 2 世代循環（台數峰值與下降速度）", "是（s2_g28、s2_dec；Sens、combo）", "只有 Switch 一個前代可類比，峰值年份不可知", "Switch 2 累計 sell-in 與季度同比"),
          ("匯率（日圓兌美元；海外銷售占比 78.9%）", "是（Sens：fx）", "營收以日圓報、海外單價以外幣計", "公司半期平均匯率假設"),
          ("零組件（記憶體）與關稅成本", "是（hwx_27、hwx_28）", "上半期含關稅退款一次性；下半期成本影響大於上半期（公司說明）", "硬體毛利率與公司成本指引"),
          ("The Pokémon Company 權益法收益與股權價值", "是（inv_v：五年平均收益 × 15 倍；低＝帳面值）", "未上市，沒有市場價格；15 倍是自設，權益法投資收益 FY2026 為 82.8、五年平均 40.3", "權益法投資收益與 Pokémon 相關作品週期"),
          ("下一世代主機與終值（FY2032 為下降期）", "是（tv_cyc、tv_alt）", "終值基準取 FY2028–FY2032 平均，隱含下一代接得上；只用 FY2032 與替代法列 Sens", "公司對下一代平台的揭露")):
    r_ = rrd[0]; rrd[0] += 1
    for c, v in enumerate(t, 1): RD.cell(r_, c, v)
rd("sp3", '""')
rd("h_load", '"承重最大的 Assumed／Analogy 與可證偽指標"', formula=True)
rd("l1", '"世代循環（s2_g28 基準 +10%，區間 −15%～+25%；s2_g29 基準 0%，區間 −15%～+25%；s2_dec 基準 15%，區間 8%–25%；s2_h2r 基準 1.54＝公司全年計畫 16.50 百萬台，區間 0.9–1.8）：類比 Switch FY3/2019–21 年增 +13%／+24%／+37%，FY3/2022–26 年變動 −20%／−22%／−13%／−31%／−65%；Switch 2 無實績；可證偽：Switch 2 累計 sell-in 季度路徑與公司指引的修正。"')
rd("l2", '"軟體單位經濟（att_dec 基準 18%，區間 10%–28%，Analogy；pi 基準 0%，區間 −4%～+3%；rpu_h2s 基準 1.0）：Switch 每台購買本數年降平均約 20%；每本營收含第一方比重變動；可證偽：每季軟體 sell-in ÷ 平均基數與每本軟體營收（Derived）。"')
_psonly = next(r_ for k_, sd_, r_, _ in SE_ROWS if k_ == "rel_ps_only")
rd("l3", f'"相對倍數 rel_mult（cm_adj，基準 geo_base＝PS 讀數，區間 20 季最低到最高）與同業 P/S：本公司現行 P/S 相對值（Val 頁 rel）；PSG 有效點僅 {RM["psg_stats"]["n"]} 低於門檻；rel_mult 只用 PS 讀數時加權目標價（Sens）約 "&TEXT(Sens!D{_psonly},"#,##0")&" 日圓、評等 "&Sens!H{_psonly}&"（基準 "&TEXT(Val!B{VR["tp"]},"#,##0")&"）；這是 Comparable 腿最脆弱的判斷（relmult_hist 方法 v2）。可證偽：現行相對值持續偏離 rel_mult。"')
rd("l4", '"折現率與終值：Beta 只有 stockanalysis 單一來源 0.21（Blume 調整 0.47；低 0.21、高 1.0；對照：七家同業中位 0.38 的 Blume 調整 0.585，Sens 有對照案），WACC 約 5%；終值基準取 FY2028–FY2032 平均 NOPAT（tv_cyc＝1），只用 FY2032（tv_cyc＝0）與替代法 FCFF×(1+g)（tv_alt）列 Sens；g＝2%、RONIC＝WACC。AI 參數（ai_dev、aier、ai_att）為次要 Assumed（區間見 In）。可證偽：第二個 Beta 來源與下一世代平台揭露。"')
rd("sp4", '""')
rd("h_na", '"不適用說明"', formula=True)
rd("na1", '"不適用：Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics 對照：任天堂不自建 AI 算力，AI 成本以向模型商購買的 token 計（員工工具）。"')
rd("na2", '"不適用：三層協調（Coord 頁、對帳中旗標、兩讀數）：非 Siliconomics 覆蓋。"')
rd("na3", '"股數：流通股 1,152.919 百萬股（發行減庫藏）；稀釋證券未見揭露（稀釋 EPS 列「—」）；ASR、可轉債：無。淨債務：租賃 7.512 十億日圓（2026-03-31，有價證券報告書），無借款、無社債；半期報告書沒有單列租賃負債。"')
rd("na4", '"本版未做先驗。"')
rd("unit", '"本次產業的單位經濟原型（遊戲，硬體＋軟體平台）：硬體營收＝各機型台數 × 單價（世代循環）；軟體營收＝平均安裝基數 × 每台年購買本數 × 每本營收（第一方全額、第三方權利金、數位）；IP 相關收入（電影、權利金）另列；AI 增量＝研發費節省，AI 侵蝕＝AI 供給造成每本營收與注意力下降，推論成本＝員工工具用量；變數待 unit_economics 擴充；詳見 repo README。"')
rd("nf", '"未找到／未查：各機型硬體營收與單價（公司不揭露，分不出來）；第一方與第三方軟體營收各自金額；AI 營收、AI 專案成本與推論成本；股票薪酬；半期報告書的租賃負債（2026-09-30；以 2026-03-31 的 7.512 近似）；第二個 Beta 來源（investing.com 抓取失敗）；關稅退款日圓金額原檔（公司說明約 300 百萬美元）；The Pokémon Company 帳面值明細；FY2028 營收共識；盈餘型同業倍數；各說明資料 PDF 為 WebFetch 摘要模型轉錄，未逐字人工核對（curl 被拒）。"')
rd("sp5", '""')
rd("h_ws", '"工作表：README、In、Hist、PL、CF、Val、Recon、RevDCF、Sens、Sources"', formula=True)
RD.column_dimensions["A"].width = 160; RD.column_dimensions["B"].width = 16; RD.column_dimensions["C"].width = 50; RD.column_dimensions["D"].width = 40
# ================= Sources =================
SO["A1"] = "Sources — 來源與版本"
SO["A2"] = "Tokenomics 快照"; SO["B2"] = f"{TKV}（{TK['source']['file']}；commit {TK['source']['commit'][:8]}；擷取 {TK['source']['extractedAt']}；names：data/tk_names.txt；重現檢查 import_tokenomics.py --check）"
SO["A3"] = "事實總帳"; SO["B3"] = f"data/facts_nintendo.csv／json（{len(FJ)} 列）；研究包 data/research_nintendo.md"
SO["A4"] = "公開資料局限"; SO["B4"] = "決算短信、決算說明資料、Annual Report 經 WebFetch 摘要模型轉錄，PDF 原文未逐字人工核對（curl 被拒）；跨檔互核已修正兩處欄位錯置；資料商只作第二來源。"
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
rm = {"R": R, "IX": IX, "VR": VR, "RVR": RVR, "RCR": RCR, "RDR": RDR, "GATE": GATE, "CK1": CK1, "CK2": CK2, "INR": INR, "SCN_H": SCN_H, "HD": HD,
      "SE": {"BASE": SE_BASE, "ST": SE_ST, "BID": SE_BID, "HDR": SE_HDR, "END": SE_END, "T0": SE_T0, "T1": SE_T1, "T2": SE_T2, "K0": SE_K0, "KR": SE_KR, "FPR": SE_FPR},
      "SE_ROWS": SE_ROWS, "CASES": [(k, sd, st) for k, sd, st, _ in cases], "RISK_HDR": RISK_HDR, "HR": HR, "BUILD_ID": BUILD_ID, "FPR": FPR, "IN_END": IN_END, "SCN_SEC": SCN_SEC}
json.dump(rm, open(os.environ.get("ROWMAP", os.path.join(HERE, "data", "rowmap.json")), "w", encoding="utf-8"), ensure_ascii=False)
print("saved", A.out, BUILD_ID)
