# Nexon（東證 3659）個股模型 v0.1（遊戲次產業；自建命題＝開發與營運成本下降 × 長營運 IP 的付費使用者經濟；12 月制、IFRS）
# 用法：python3 build_nexon.py raw.xlsx [--sens sens.json] [--set 鍵=值 ...]；再以 LibreOffice 重算（make_v01.sh）。
# 金額：十億日圓（¥B）；股數：百萬股；每股：日圓；FY＝12 月制（FY2026＝2026-01～12）。評價日 2026-09-30（最近可得資產負債表，Q3 2026）。
# 本版未做先驗。Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics、三層協調：不適用（見 README）。命題模組為自建，標「待 unit_economics 擴充」。
import sys, os, re, json, argparse, hashlib, datetime, importlib.util
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
HERE = os.path.dirname(os.path.abspath(__file__))
ap = argparse.ArgumentParser(); ap.add_argument("out"); ap.add_argument("--sens"); ap.add_argument("--set", action="append", default=[])
A = ap.parse_args()
_pxp = os.path.join(HERE, "..", "data", "tools", "px.py")
_pxs = importlib.util.spec_from_file_location("swai_px", _pxp); PX = importlib.util.module_from_spec(_pxs); _pxs.loader.exec_module(PX)
PXC = PX.close("NEXON"); PXR = PX.rf("JP"); PXF = PX.fx("USDJPY"); PXK = PX.fx("USDKRW")      # 全批統一市場輸入（G14）；不寫死
PXDS = PXC["date"]; PXDD = datetime.date.fromisoformat(PXDS)
OVR = {k: float(v) for k, v in (s.split("=", 1) for s in A.set)}
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
VER = "v0.3"; VDATE = "2026-12-29"
TKFILE = "data/tokenomics_snapshot_v22.6.json"
def _bid():
    h = hashlib.sha256()
    for fn in ["build_nexon.py", "data/facts_nexon.json", TKFILE, "../data/relmult_hist/out/nexon.json", f"../data/relmult_hist/out/peer_ps_{PX.DATE}_nexon.json", "../data/tools/px.py", os.path.relpath(PX.CLOSES_FILE, HERE), os.path.relpath(PX.PARAMS_FILE, HERE)]:
        h.update(fn.encode()); h.update(open(os.path.join(HERE, fn), "rb").read())
    return f"nexon-{VER}-{h.hexdigest()[:10]}"
BUILD_ID = _bid()
FJ = {x["id"]: x for x in json.load(open(os.path.join(HERE, "data/facts_nexon.json"), encoding="utf-8"))}
TK = json.load(open(os.path.join(HERE, TKFILE), encoding="utf-8"))
RM = json.load(open(os.path.join(HERE, "../data/relmult_hist/out/nexon.json"), encoding="utf-8"))["groups"]["all"]; RMS = RM["sens"]
PPF = f"peer_ps_{PX.DATE}_nexon.json"
PP = json.load(open(os.path.join(HERE, "../data/relmult_hist/out", PPF), encoding="utf-8"))["companies"]["nexon"]; PPG = PP["groups"]["all"]; PPP = PPG["peers"]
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
R5 = [("kr", "韓國"), ("cn", "中國"), ("jp", "日本"), ("ne", "北美及歐洲"), ("ot", "其他地區")]
# ================= Hist（先建；In 的衍生值引用本頁）=================
HI["A1"] = "Hist — 歷史財務（金額 ¥B；公式只引用本頁；來源與標記見各列）。上段＝年度 FY2021–FY2025（C–G 欄，12 月制）；下段＝季度 2025Q1–2026Q3（C–I 欄）與 9M／TTM 加總（J–L 欄）。營收地區為「依客戶所在地」（有價證券報告書與決算說明資料口徑），不是 IFRS 8 子公司所在地分部。"
hdr(HI, 3, ["項目", "單位", "FY2021", "FY2022", "FY2023", "FY2024", "FY2025", "標記", "來源"])
HR = {}
def hrow(key, label, unit, vals, tag, src, scale=1.0, nd=6):
    rr = 4 + len(HR); HR[key] = rr
    HI.cell(rr, 1, label); HI.cell(rr, 2, unit)
    for j, v in enumerate(vals):
        if v is not None: HI.cell(rr, 3 + j, round(v / scale, nd)).font = BLUE
    HI.cell(rr, 8, tag); HI.cell(rr, 9, src)
Y5 = range(2021, 2026)
def fl(pat, ys=Y5): return [FJ.get(pat.format(y), {}).get("value") for y in ys]
SRC_IS = "有價證券報告書 FY2025（EDINET，2026-03-24）主要經營指標五年表與連結損益計算書；FY2023 營業利益為決算新聞稿十億日圓位"
hrow("rev", "合併營收", "¥B", fl("rev.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("oi", "營業利益（FY2021–22 未找到）", "¥B", [None, None] + fl("oi.fy{}", range(2023, 2026)), "Verified", SRC_IS, 1000.0)
hrow("cogs", "營業成本", "¥B", [None, None, None] + fl("cogs.fy{}", (2024, 2025)), "Verified", SRC_IS, 1000.0)
hrow("sga", "銷管費", "¥B", [None, None, None] + fl("sga.fy{}", (2024, 2025)), "Verified", SRC_IS, 1000.0)
hrow("oinc", "其他收益", "¥B", [None, None, None] + fl("oinc.fy{}", (2024, 2025)), "Verified", SRC_IS, 1000.0)
hrow("oexp", "其他費用", "¥B", [None, None, None] + fl("oexp.fy{}", (2024, 2025)), "Verified", SRC_IS, 1000.0)
hrow("pti", "稅前利益", "¥B", fl("pti.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("ni", "歸屬母公司淨利", "¥B", fl("ni.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("eps", "基本 EPS（日圓）", "日圓", fl("eps.fy{}"), "Verified", SRC_IS, 1.0)
hrow("emp", "合併員工數（期末）", "人", fl("emp.fy{}"), "Verified", "有價證券報告書主要經營指標", 1.0)
for k, z in R5:
    hrow("r_" + k, f"營收（依客戶所在地）：{z}（FY2021–23 未找到）", "¥B", [None, None, None] + fl(f"reg.{k}.fy" + "{}", (2024, 2025)), "Verified", "有價證券報告書「依客戶所在地的營收」", 1000.0)
hrow("pl_pc", "營收（依平台）：PC 線上遊戲", "¥B", [None, None, None] + fl("plat.pc.fy{}", (2024, 2025)), "Verified", "有價證券報告書", 1000.0)
hrow("pl_mob", "營收（依平台）：手機遊戲", "¥B", [None, None, None] + fl("plat.mob.fy{}", (2024, 2025)), "Verified", "有價證券報告書", 1000.0)
hrow("rd", "研究開發費", "¥B", [None, None, None] + fl("rd.fy{}", (2024, 2025)), "Verified", "有價證券報告書", 1000.0)
hrow("sbc", "股票薪酬（權益交割型；現金流量表加回口徑）", "¥B", [None, None, None] + fl("sbc.fy{}", (2024, 2025)), "Verified", "有價證券報告書 IFRS 2 附註（合計「株式報酬費用」FY2025 為 5.767、FY2024 為 3.981）", 1000.0)
hrow("da", "折舊攤銷（含使用權資產）", "¥B", [None, None, None] + fl("da.fy{}", (2024, 2025)), "Verified", "現金流量表", 1000.0)
hrow("capex", "資本支出（有形固定資產＋無形資產取得支出）", "¥B", [None, None, None] + [(FJ[f"capex_ppe.fy{y}"]["value"] + FJ[f"capex_int.fy{y}"]["value"]) for y in (2024, 2025)], "Verified", "現金流量表", 1000.0)
hrow("dps", "每股股利（日圓）", "日圓", fl("dps.fy{}"), "Verified", "有價證券報告書；FY2025＝中間 15＋期末 30", 1.0)
hrow("top3", "三大 IP（MapleStory、D&F、FC）營收（公司揭露）", "¥B", [None, None, None, None, fv("top3.fy2025")], "Verified", "FY2025 決算新聞稿；各 IP 絕對營收未揭露（只有年增率）", 1000.0)
HI.column_dimensions["A"].width = 52; HI.column_dimensions["I"].width = 70
def HC(key, y): return f"Hist!{'CDEFG'[y - 2021]}{HR[key]}"
for nm_, key_ in (("h_rev25", ("rev", 2025)), ("h_rjp25", ("r_jp", 2025)), ("h_sbc25", ("sbc", 2025)), ("h_sbc24", ("sbc", 2024)), ("h_rev24", ("rev", 2024)), ("h_da25", ("da", 2025)), ("h_capex25", ("capex", 2025)), ("h_emp25", ("emp", 2025))):
    dn(nm_, "Hist!$" + "CDEFG"[key_[1] - 2021] + "$" + str(HR[key_[0]]))
# ---- 季度與 9M／TTM ----
QS = ["25Q1", "25Q2", "25Q3", "25Q4", "26Q1", "26Q2", "26Q3"]
qr0 = 4 + len(HR) + 2
HI.cell(qr0, 1, "季度（百萬日圓，除另註；成本明細未經會計師查核，說明資料註記）").font = BOLD
hdr(HI, qr0 + 1, ["項目", "單位"] + ["2025Q1", "2025Q2", "2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3", "9M 2026（Q1–Q3）", "9M 2025（Q1–Q3）", "TTM（2025Q4–2026Q3）"])
QR = {}
QKEYS = [("kr", "營收：韓國"), ("cn", "營收：中國"), ("jp", "營收：日本"), ("ne", "營收：北美及歐洲"), ("ot", "營收：其他地區"), ("pc", "營收：PC／主機"), ("mob", "營收：手機"), ("rev", "合併營收"), ("oi", "營業利益"), ("ni", "歸屬母公司本期利益"),
         ("c_roy", "營業成本：權利金"), ("c_pers", "營業成本：人事費"), ("c_oth", "營業成本：其他"), ("s_pers", "銷管費：人事費"), ("s_pay", "銷管費：支付手續費"), ("s_rd", "銷管費：研究開發費"),
         ("s_adv", "銷管費：廣告宣傳費"), ("s_dep", "銷管費：折舊攤銷"), ("s_oth", "銷管費：其他"), ("oinc", "其他收益"), ("oexp", "其他費用"), ("imp", "其他費用中的減損損失"),
         ("fin_i", "金融收益"), ("fin_c", "金融費用"), ("pti", "稅前利益"), ("tax", "法人所得稅費用")]
for i, (k, lab) in enumerate(QKEYS):
    rr = qr0 + 2 + i; QR[k] = rr
    HI.cell(rr, 1, lab); HI.cell(rr, 2, "百萬日圓")
    for j, q in enumerate(QS): HI.cell(rr, 3 + j, fv(f"q.{k}.{q}")).font = BLUE
    HI.cell(rr, 10, f"=SUM(G{rr}:I{rr})"); HI.cell(rr, 11, f"=SUM(C{rr}:E{rr})"); HI.cell(rr, 12, f"=SUM(F{rr}:I{rr})")
KP = [("mau", "KPI：主要 PC／主機基本免費遊戲 MAU（定義與標題範圍未揭露）", "百萬人"), ("pu", "KPI：付費使用者數（同上）", "百萬人"), ("prate", "KPI：付費率（同上）", "%"), ("arppu", "KPI：ARPPU（同上；期間單位未定義）", "日圓"),
      ("fxkrw", "適用匯率：日圓／100 韓元", "日圓"), ("fxcny", "適用匯率：日圓／人民幣", "日圓"), ("fxusd", "適用匯率：日圓／美元", "日圓"), ("heads", "合併員工數（期末，不含約聘）", "人")]
for i, (k, lab, u) in enumerate(KP):
    rr = qr0 + 2 + len(QKEYS) + i; QR[k] = rr
    HI.cell(rr, 1, lab); HI.cell(rr, 2, u)
    for j, q in enumerate(QS): HI.cell(rr, 3 + j, fv(f"q.{k}.{q}")).font = BLUE
for k, rr in QR.items():
    if k in [x[0] for x in QKEYS]:
        for nm_, col in (("q9", "J"), ("q9p", "K"), ("qt", "L"), ("q3", "I"), ("q3p", "E"), ("q4p", "F")): dn(f"{nm_}_{k}", f"Hist!${col}${rr}")
dn("q4p_heads", f"Hist!$F${QR['heads']}")
FXR = QR["fxusd"]
# ================= In =================
IN["A1"] = "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁、不進目標價；情境 A／B／C 的驅動見最後一節「情境驅動對照」）。金額 ¥B；股數百萬股；每股日圓。標記：Verified／Interested-party／Analogy／Assumed／Derived（Analogy、Assumed 給低／高區間）"
IN["A2"] = f"事實總帳 data/facts_nexon.csv；Tokenomics {TKV} 快照 {TKFILE}（只讀 IF_ 名稱）。評價日 2026-09-30、股價基準日 {PXDS}（讀 software_ai/data/px/closes_{PX.DATE}.csv，經 data/tools/px.py）。FY＝12 月制（FY2026＝2026-01～12）；FY2026E＝9M 實績＋Q4 估。"
hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "說明", "來源誘因（Interested-party 列）"])
ROWS = []; INR = {}
def sec(t): ROWS.append(("sec", t))
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, item, unit, lo, base, hi, tag, src, note="", inc=""):
    if tag == "Interested-party" and not inc: inc = IV
    ROWS.append(_tdb.own_row((key, item, unit, lo, base, hi, tag, src, note, inc), __file__, has_src2=False))
D = datetime.date
def ratio_row(key, item, num, den, hi_fn, lo_fn, note):
    inp(key, item, "比率", lo_fn, f"=({num})/({den})", hi_fn, "Derived", "Hist 頁季度表 TTM（2025Q4–2026Q3；含一個完整季節循環）", note)
def rr_(k, a): return sum(fv(f"q.{k}.{q}") for q in a)
Q9 = QS[4:]; Q25 = QS[:4]
def rat9(ks, a): return sum(rr_(k, a) for k in ks) / rr_("rev", a)
sec("A. 日期、現價、股數與資產負債（評價日 2026-09-30）")
inp("data_date", "資料截止日", "日期", None, D(2026, 12, 7), None, "Derived", "本代理讀取日（最近實績＝2026 年第 3 季，2026-11-10 公布）；市場輸入 " + PXDS)
inp("px_date", "股價基準日（現價日）", "日期", None, PXDD, None, "Verified", f"software_ai/data/px/closes_{PX.DATE}.csv 列 NEXON（{PXDS}）")
inp("val_date", "評價日（最近可得資產負債表日：2026 年第 3 季末）", "日期", None, D(2026, 9, 30), None, "Verified", fsrc("bs.cash.q326"))
inp("tp_date", "目標時點＝EDATE(股價基準日,12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "原則第 10 節第 26 條")
inp("px", f"現價（{PXDS} 收盤）", "日圓", None, PXC["close"], None, "Verified", f"software_ai/data/px/closes_{PX.DATE}.csv 列 NEXON（{PXDS}；Yahoo Finance 日線收盤，未還原股利，經 data/tools/px.py）；2026-09-30 基準日已除特別股利 415 日圓，現價為除息後價格")
inp("sh_now", "流通股數（2026-09-30；已發行扣自己株式）", "百萬股", None, fv("sh.out.div"), None, "Verified", fsrc("sh.out.div"), "決算短信封面；互核：Q3 加權平均 780.8（本期利益 ÷ EPS）、資料商 780.1。共用同業檔沿用 784.38（2026-06-30 舊值，註銷與買回前）")
inp("opt_n", "股票選擇權未行使數量（2025-12-31；特別股利調整前）", "百萬股", 0.0, fv("opt.n") / 1e6, None, "Verified", fsrc("opt.n"), "低＝不計稀釋；2026 年第 3 季因特別股利調整履約價，調整後數量與價格原檔未取得（調整使履約價下降，稀釋略增）")
inp("opt_k", "股票選擇權加權平均履約價（2025-12-31；調整前）", "日圓", None, fv("opt.k"), None, "Verified", fsrc("opt.k"))
inp("rsu_n", "無償新股預約權（零履約價；2026-04-10 授與）", "百萬股", None, fv("rsu.n") / 1e6, None, "Verified", fsrc("rsu.n"), "全額計入")
inp("sh_dil", "評價日稀釋股數＝流通股＋無償新股預約權＋選擇權庫藏股法（現價）", "百萬股", None, "=sh_now+rsu_n+opt_n*MAX(0,1-opt_k/px)", None, "Derived", "DCF 規格第 3 節；H1 2026 稀釋 EPS 109.67 對基本 109.96（−0.26%）作互核", "選擇權淨增股數約 0.5%、無償新股預約權 0.35%；與 H1 稀釋 EPS 隱含的 0.26% 同向（H1 加權期間較早，價格較低）")
inp("cash_0", "現金及約當現金＋其他存款（2026-09-30；其他存款為流動、原始到期日超過 90 天，依規格第 3a 節計入）", "¥B", None, (fv("bs.cash.q326") + fv("bs.dep.q326")) / 1000, None, "Verified", fsrc("bs.cash.q326") + "；" + fsrc("bs.dep.q326"), "受限預金 17.2 與存出保證金 9.9 列在其他金融資產，沒有混入這一項（2025 年有價證券報告書附註 12）")
inp("inv_v", "非營業投資：權益法投資（帳面；2026-09-30）＋其他公允價值投資（2026-06-30）", "¥B", 0.0, (fv("bs.eqm.q326") + fv("bs.fvinv.h1")) / 1000, (fv("bs.eqm.q326") + fv("bs.fvinv.h1") + 16.4) / 1000 if False else 199.9, "Verified", fsrc("bs.eqm.q326") + "；" + fsrc("bs.fvinv.h1"), "規格第 3a 節：非上市者帳面不等於可變現價值，低案設 0；高案另加無形資產內的比特幣 16.4（附註 7）；公允價值投資中約 92 十億日圓為第三層級（非上市）")
inp("fin_lease", "租賃負債（2026-09-30）", "¥B", None, fv("bs.lease.q326") / 1000, None, "Verified", fsrc("bs.lease.q326"), "規格第 3a 節租賃全額計入（流動 7.6＋非流動 24.0）")
inp("debt_0", "借款（2026-09-30；無）", "¥B", None, 0.0, None, "Verified", fsrc("bs.debt.q326"))
inp("mi_0", "非控制權益（2026-09-30）", "¥B", None, fv("bs.nci.q326") / 1000, None, "Verified", fsrc("bs.nci.q326"), "G8：只在 DCF 股權橋扣一次；Comparable 用市值口徑的 P/S，不再扣（v0.2 更正）")
inp("div_pay", "已宣告未支付特別股利（415 日圓 × 流通股；基準日 2026-09-30、2026-11-25 支付；評價日現金內含，現價為除息後）", "¥B", None, fv("div.special") / 1000, None, "Verified", fsrc("div.special"), "對評價日後的股東不屬於估值，自股權價值扣除（Sens 不設）")
inp("dps_tgt", "評價日到目標時點之間除息的普通股利（FY2026 期末 30＋FY2027 中間 30）", "日圓", 45.0, 60.0, 75.0, "Interested-party", "公司已公告 FY2026 普通股利全年 60 日圓（中間 30 已付、期末 30 預告）；FY2027 中間假設同為 30", "v0.1 用 FY2025 已發放的 45；低＝45，高＝75")
sec("B. 命題模組（自建，待 unit_economics 擴充）：營收 ＝ 依客戶所在地五個地區 ×（量的路徑 × ARPPU 定價權 × AI 營收增量 × 匯率傳導）")
inp("fx_spot", f"USD/JPY（{PXF['date']} 收盤，現價日即期）", "日圓/US$", None, PXF["rate"], None, "Verified", f"software_ai/data/px/closes_{PX.DATE}.csv 列 FX_USDJPY（經 data/tools/px.py）", "FY2026 Q4 與 FY2027 起全期持平採即期（G14 第 2 節：原為未查證假設者改讀現價日即期）")
inp("fx", "USD/JPY：FY2027 起全期持平（基準＝現價日即期）", "日圓/US$", 144.6, "=fx_spot", 175.0, "Assumed", "低＝2025Q2 公司適用匯率 144.59；高＝175（假設日圓續貶）", "以美元兌日圓代表韓元、人民幣與美元（Analogy）：2026Q3 對去年同期，韓元 +5.5%、人民幣 +14.1%、美元 +8.0%（公司適用匯率）")
_uj = "+".join(f"Hist!G{QR[k]}:I{QR[k]}" for k in ("cn", "ne", "ot")); _ur = f"Hist!G{FXR}:I{FXR}"
inp("fx_26", "USD/JPY：FY2026 中國、北美及歐洲、其他地區營收隱含的有效匯率（日圓營收合計 ÷ 美元營收合計；前三季用各季公司適用匯率，第四季營收＝Q3×季節比、匯率沿用 Q3）", "日圓/US$", None,
    f"=(SUMPRODUCT({_uj})+q3_cn*q43_cn+q3_ne*q43_ne+q3_ot*q43_ot)/(SUMPRODUCT(({_uj})/{_ur})+(q3_cn*q43_cn+q3_ne*q43_ne+q3_ot*q43_ot)/Hist!I{FXR})", None, "Derived", "Hist 頁季度表：三地區營收與公司決算說明資料 p.33 適用匯率（2026Q1 156.86、Q2 159.49、Q3 159.25）；公司 Q4 假設 157.98（Interested-party，不採）", "與營收端口徑一致（第四季隱含沿用 Q3 匯率），非簡單平均、非現價日即期")
inp("fxk_spot", f"USD/KRW（{PXK['date']} 收盤，現價日即期）", "韓元/US$", None, PXK["rate"], None, "Verified", f"software_ai/data/px/closes_{PX.DATE}.csv 列 FX_USDKRW（經 data/tools/px.py）", "用於推日圓兌韓元：韓國地區約占營收 53%，以 USD/JPY 代表會漏掉韓元對美元的獨立變動")
inp("krw_spot", "日圓／100 韓元（現價日即期；＝USD/JPY 即期 ÷ USD/KRW × 100）", "日圓/100韓元", None, "=fx_spot/fxk_spot*100", None, "Derived", "同上兩列", "Q3 2026 公司適用匯率 11.24，即期較高約 8.8%")
inp("krw", "日圓／100 韓元：FY2027 起全期持平（基準＝現價日即期）", "日圓/100韓元", 10.0, "=krw_spot", 14.0, "Assumed", "低＝約 2025 年水準偏低端；高＝韓元再升", "韓國地區營收乘 krw÷krw_26（營收基期）、外幣人事成本乘 krw÷krw_c（TTM 成本基期）；其餘外幣地區（中國、北美及歐洲、其他）乘 fx÷fx_26（USD/JPY 代表，Analogy）")
_kj = f"Hist!G{QR['kr']}:I{QR['kr']}"; _kr = f"Hist!G{QR['fxkrw']}:I{QR['fxkrw']}"
inp("krw_26", "日圓／100 韓元：FY2026 韓國營收隱含的有效匯率（營收基期）＝日圓營收合計 ÷ 韓元營收合計；前三季用各季公司適用匯率，第四季營收＝Q3 日圓營收×季節比、匯率沿用 Q3 適用匯率", "日圓/100韓元", None,
    f"=(SUM({_kj})+q3_kr*q43_kr)/(SUMPRODUCT({_kj}/{_kr})+q3_kr*q43_kr/Hist!I{QR['fxkrw']})", None, "Derived", "Hist 頁季度表：韓國地區營收（百萬日圓）與公司決算說明資料適用匯率（2026Q1–Q3）", "與營收端一致：FY2026 韓國營收的第四季是以 Q3 日圓營收乘季節比推得，隱含沿用 Q3 匯率；不是現價日即期")
inp("krw_c", "日圓／100 韓元：TTM 成本期間平均（2025Q4–2026Q3 公司適用匯率簡單平均；人事＋研發成本基期）", "日圓/100韓元", None, f"=AVERAGE(Hist!F{QR['fxkrw']}:I{QR['fxkrw']})", None, "Derived", "公司決算說明資料適用匯率（2025Q4–2026Q3）", "成本基期 cph_26 取 TTM 人事＋研發除以現員工數，故匯率基期用同一 TTM 期間")
inp("fcs", "外幣成本占比：人事＋研發成本中以外幣（主要是韓元）發生者", "比率", 0.6, 0.85, 0.95, "Assumed", "2025 年底員工 9,834 人，韓國 8,342 人（84.8%）、日本 233、中國 184、北美 187、其他 888（有價證券報告書第 17 頁）；以人數占比代替成本占比，區間涵蓋 60–95%", "公司自揭匯率敏感度（Interested-party）只作 Recon 對照，不反推本參數")
inp("os", "非日圓營收占比（對照用，已不進公式：匯率改按地區（韓國用韓元，其他外幣地區用 USD/JPY，日本不乘））", "比率", None, "=1-h_rjp25/h_rev25", None, "Derived", "有價證券報告書依客戶所在地營收", "互核：公司 Q4 敏感度（美元兌日圓每 1 日圓，營收 0.71 十億日圓，約占 Q4 營收中點 0.63%＝彈性約 0.99，Interested-party）")
REGSRC = "Q3 2026 決算說明資料季度表（公司揭露）；FY2025 與 9M 2026 y/y 見 Hist 頁"
inp("gq4_kr", "公司 2026 年第四季營收指引中點：韓國", "¥B", 69.3, 72.3, 75.3, "Interested-party", "https://www.morningstar.com/news/business-wire/20261110389934/nexon-releases-earnings-for-third-quarter-2026", "指引區間 69.3–75.3；v0.1 用去年第四季對第三季的比值，第四季營收高於指引上緣")
inp("gq4_cn", "公司 2026 年第四季營收指引中點：中國", "¥B", 9.2, 10.25, 11.3, "Interested-party", "https://www.morningstar.com/news/business-wire/20261110389934/nexon-releases-earnings-for-third-quarter-2026", "指引區間 9.2–11.3；v0.1 用去年第四季對第三季的比值，第四季營收高於指引上緣")
inp("gq4_jp", "公司 2026 年第四季營收指引中點：日本", "¥B", 3.1, 3.5, 3.9, "Interested-party", "https://www.morningstar.com/news/business-wire/20261110389934/nexon-releases-earnings-for-third-quarter-2026", "指引區間 3.1–3.9；v0.1 用去年第四季對第三季的比值，第四季營收高於指引上緣")
inp("gq4_ne", "公司 2026 年第四季營收指引中點：北美及歐洲", "¥B", 12.9, 13.5, 14.1, "Interested-party", "https://www.morningstar.com/news/business-wire/20261110389934/nexon-releases-earnings-for-third-quarter-2026", "指引區間 12.9–14.1；v0.1 用去年第四季對第三季的比值，第四季營收高於指引上緣")
inp("gq4_ot", "公司 2026 年第四季營收指引中點：其他地區", "¥B", 13.2, 13.75, 14.3, "Interested-party", "https://www.morningstar.com/news/business-wire/20261110389934/nexon-releases-earnings-for-third-quarter-2026", "指引區間 13.2–14.3；v0.1 用去年第四季對第三季的比值，第四季營收高於指引上緣")
inp("gq4_oi", "公司 2026 年第四季營業利益指引中點", "¥B", 4.010, 7.8595, 11.709, "Interested-party", "https://www.morningstar.com/news/business-wire/20261110389934/nexon-releases-earnings-for-third-quarter-2026", "指引區間 4.010–11.709；v0.1 隱含 13.4，高於指引上緣")
inp("q4_rev", "2026 年第四季營收（五地區指引中點合計）", "¥B", None, "=gq4_kr+gq4_cn+gq4_jp+gq4_ne+gq4_ot", None, "Derived", "上列合計")
for k, z in R5:
    inp(f"q43_{k}", f"Q4 2026 對 Q3 2026 營收比：{z}", "倍", None, f"=gq4_{k}*1000/q3_{k}", None, "Derived", f"公司第四季指引中點 ÷ 第三季實績；對照：2025Q4 ÷ 2025Q3＝{fv('q.' + k + '.25Q4') / fv('q.' + k + '.25Q3'):.3f}", "Q4 為評價日後第一欄")
gnote = {"kr": "FY2024→FY2025 +28.2%；9M 2026 y/y +2.6%、Q3 +17.1%（MapleStory 韓國 +19%、D&F 韓國線上遊戲 −33% 為 Dungeon&Fighter 合計）",
         "cn": "FY2024→FY2025 −33.3%；9M 2026 y/y −16.9%、Q3 −7.1%；中國由授權夥伴營運，季度波動大（2025 各季 16.7～37.6）",
         "jp": "FY2024→FY2025 −21.1%；9M 2026 y/y −12.3%", "ne": "FY2025 +61%（ARC Raiders 2025-10-30 上市）；2026Q1 遞延認列後逐季遞減；FY2026E 含一次性高基期，FY2027 預設遞減",
         "ot": "FY2024→FY2025 +23.3%；9M 2026 y/y +76%（MapleStory 全球版、台灣等）"}
for k, z, lo_, b_, hi_ in (("kr", "韓國", -0.08, 0.03, 0.10), ("cn", "中國", -0.20, -0.05, 0.10), ("jp", "日本", -0.10, -0.03, 0.05), ("ne", "北美及歐洲", -0.30, -0.10, 0.10), ("ot", "其他地區", -0.05, 0.10, 0.30)):
    inp(f"g27_{k}", f"FY2027 量的年增（排除匯率、ARPPU 定價權與 AI 項）：{z}", "比率", lo_, b_, hi_, "Assumed", gnote[k], "FY2027 後向長期成長 gL 以 fade 逐年收斂；點值為判斷，區間涵蓋近三年觀察")
inp("gL", "長期量的年增（FY2028 起 g27 向本值逐年收斂的終點）", "比率", 0.01, 0.03, 0.04, "Assumed", "FY2021–25 營收年增 29%、20%、5%、6%（合併，含匯率）；公司無長期目標揭露", "只有同業與歷史類比；低於終值成長 g 的上緣")
inp("fade", "收斂係數：g(t)＝gL＋(g27−gL)×fade^(t−FY2027)", "倍", 0.40, 0.60, 0.80, "Assumed", "無證據", "")
inp("pi", "IP 定價權／ARPPU：年變動（排除匯率與 AI 侵蝕；FY2027 起）", "比率", -0.04, 0.0, 0.03, "Assumed", "公司 ARPPU（定義未揭露）2025Q3 13,705→2026Q3 18,269（+33%）、付費率 19.9%→21.0%，付費人數 2.6→2.4 百萬；但標題範圍與期間單位未揭露、水準與營收分項對不起來，量與價分不出來", "承重 Assumed；可證偽：公司揭露的 ARPPU 與付費率逐季（Hist 頁）與道具定價公告")
sec("C. 命題模組：成本側＝人數 × 每人成本（人事＋研究開發）× AI 節省；權利金、支付手續費、廣告宣傳費隨營收")
inp("hc_sep", "合併員工數（2026-09-30）", "人", None, "=q4p_heads*0+Hist!I%d" % QR["heads"], None, "Verified", fsrc("q.heads.26Q3"), "開發人員數未單獨揭露（未找到）；以全體員工為人力基數，含營運、發行與管理人員")
inp("hd_q4", "2026 年第 4 季員工淨增", "人", -100.0, 0.0, 100.0, "Assumed", "2025Q3→Q4 +48；2026Q2→Q3 +6；公司稱人數低於計畫", "")
inp("gh", "員工數年增（FY2027 起）", "比率", 0.0, 0.01, 0.04, "Assumed", "FY2021–25 年增 11.7%、10.2%、13.3%、5.4%；2025-09→2026-09 +1.1%（公司稱略低於計畫）", "近一年增幅低於五年均值；基準取近一年")
inp("cph_26", "每名員工年人事＋研究開發成本（FY2026；TTM 人事費＋研發費 ÷ 2026-09-30 員工數）", "百萬日圓", None, "=(qt_c_pers+qt_s_pers+qt_s_rd)/hc_sep", None, "Derived", "Hist 頁季度表 TTM（營業成本人事費＋銷管費人事費＋研究開發費）", "FY2025 為 15.71（Derived，期末員工數）；含 2025Q4 高額獎金性人事費與 2026Q3 選擇權調整的一次性人事費（金額未揭露）")
inp("w", "每人成本年增（薪資、獎金、外包與工具）", "比率", 0.01, 0.03, 0.06, "Assumed", "FY2024 人事費未找到，無法計算歷史每人成本增幅；以通膨與韓國薪資趨勢類比（未取得證據）", "")
inp("cos_pk", "人事＋研發中列於營業成本的比例（TTM；營業成本人事費 ÷（營業成本人事費＋銷管人事費＋研發費））", "比率", None, "=qt_c_pers/(qt_c_pers+qt_s_pers+qt_s_rd)", None, "Derived", "Hist 頁季度表 TTM", "只影響毛利率與營業費用的分列，不影響營業利益")
def tt_ratio(ks): return sum(rr_(k, QS[3:]) for k in ks) / sum(rr_("rev", QS[3:]))
inp("q4_vc", "2026 年第四季變動成本合計（權利金、支付手續費、廣告宣傳費、其他；由營收與營業利益指引反推）", "¥B", None, "=q4_rev-(q4p_c_pers+q4p_s_pers+q4p_s_rd)/1000*(hc_sep+hd_q4)/q4p_heads+onet/4-gq4_oi", None, "Derived", "第四季營收指引 − 人事與研發（2025Q4 水準×員工數比）− 營業利益指引", "分項依 2025 年第四季實際組合分攤")
inp("q4_vp", "2025 年第四季變動成本合計（分攤基礎）", "百萬日圓", None, "=q4p_c_roy+q4p_s_pay+q4p_s_adv+q4p_c_oth+q4p_s_dep+q4p_s_oth", None, "Derived", "Hist 頁季度表")
RATS = (("roy_r", "權利金率（權利金 ÷ 營收", ("c_roy",)), ("pay_r", "支付手續費率（銷管費支付手續費 ÷ 營收", ("s_pay",)), ("adv_r", "廣告宣傳費率（廣告宣傳費 ÷ 營收", ("s_adv",)), ("oc_r", "營業成本其他項目率（其他營業成本 ÷ 營收", ("c_oth",)), ("osg_r", "銷管費其他項目率（折舊攤銷＋其他，÷ 營收", ("s_dep", "s_oth")))
def ratq(ks, qs): return sum(rr_(k, qs) for k in ks) / rr_("rev", qs)
for key_, lab_, ks_ in RATS:
    v_ = [ratq(ks_, q_) for q_ in (Q9, Q25, QS[3:])]; j_ = lambda p: "+".join(p + k for k in ks_)
    inp(key_, lab_ + "；FY2026 全年；FY2027 起持平）", "比率", min(v_) * 0.95, f"=(({j_('q9_')})/1000+q4_vc*({j_('q4p_')})/q4_vp)/(q9_rev/1000+q4_rev)", max(v_) * 1.05, "Derived", "Hist 頁季度表前三季實績＋公司第四季指引反推",
        f"v0.1 用最近四季率（{v_[2]:.1%}），含 ARC Raiders 上市季的高宣傳費；前三季率 {v_[0]:.1%} 漏掉第四季的季節性，故用 FY2026 全年；Sens 區間＝（9M 2026、FY2025、TTM）三者最小×0.95／最大×1.05")
inp("q4s", "FY2026 第四季成本口徑（0＝由公司營業利益指引反推；1＝2025 年第四季成本率）", "開關", None, 0.0, 1.0, "Assumed", "2025Q4 為 ARC Raiders 上市季（營收 123.6，營收端已判定不可比），成本總額不套用其成本率、只用其組合分攤；人事費仍取 2025Q4 水準×員工數比", "Sens 列 1.0 案、前三季率與最近四季率聯動案")
inp("onet", "其他收益淨額（年；其他收益－其他費用，含減損）", "¥B", -5.0, 0.0, 3.0, "Assumed", "FY2024 −15.0（含減損）、FY2025 +3.9、9M 2026 −2.1；單年波動大，無趨勢", "FY2026 以 9M 實績＋Q4 的四分之一年值")
inp("nonop", "金融損益淨額（年；利息、匯兌、金融資產評價；FY2027 起）", "¥B", 0.0, 10.0, 20.0, "Assumed", "9M 2026 淨額 37.4（含金融資產評價利益 7.5、匯兌）；FY2025 淨額 26.7；特別股利支付後可投資現金由約 836.8 降至約 512.6，以約 2% 孳息估", "只影響淨利、EPS 與收支關卡，不進 DCF（FCFF 自營業利益起算）")
sec("D. 稅、資本支出與其他現金流")
inp("te", "有效稅率（營業利益稅）", "比率", 0.261, 0.306, 0.361, "Verified", fsrc("tax.stat"), "基準＝法定有效稅率 30.6%（FY2024、FY2025）；低＝9M 2026 實際 26.1%（43.6÷166.8）；高＝FY2025 平均實際負擔 36.1%")
inp("dan_r", "折舊攤銷占營收（含使用權資產）", "比率", 0.020, "=h_da25/h_rev25", 0.030, "Derived", "現金流量表 FY2025 11.409 ÷ 475.102", "FY2024 2.3%、FY2025 2.4%")
inp("capex_r", "資本支出占營收（基準＝折舊攤銷率，含租賃資產更新）", "比率", 0.017, "=dan_r", 0.035, "Assumed", "現金資本支出 FY2024 1.7%、FY2025 2.0%（低於折舊，差額為使用權資產折舊，租賃負債已列債務）", "基準取等於折舊的維持性水準（再投資由終值 g÷RONIC 另計）；低＝現金資本支出 FY2024 比率")
inp("nwc_k", "營運資金增加 ÷ 營收增量", "倍", 0.0, 0.05, 0.15, "Assumed", "營運資金變動：FY2025 資料商 +64.8（含 ARC Raiders 遞延收入流入）、FY2024 −62.3、FY2023 +5.8（2026 年第 3 季決算短信有現金流量表，單季波動大）", "無可靠比率（單年波動大於營收增量）；基準取小值")
inp("sbc_r", "未計入營業利益的股票薪酬占營收（Sens 用；IFRS 營業利益已含股票薪酬費用）", "比率", 0.0, 0.0, 0.0, "Verified", fsrc("sbc.fy2025"), "股票薪酬已於營業成本與銷管費認列，無需另扣")
inp("sbc_ab", "SBC 加回對照：股票薪酬占營收（FY2025 權益交割型 4.417÷475.102）", "比率", fv("sbc.fy2024") / fv("rev.fy2024"), "=h_sbc25/h_rev25", 5767 / fv("rev.fy2025"), "Derived", fsrc("sbc.fy2025"), "低＝FY2024（3.220÷446.211）；高＝FY2025 合計「株式報酬費用」5.767（含非權益交割）；明確期最後一年占營收假設維持基準，遠低於 G13 門檻 15%（適用 G13：否）")
inp("dps_reg", "普通股利（日圓／股／年；FY2026 公司公告 30＋30）", "日圓", 45.0, 60.0, 75.0, "Interested-party", "FY2026 普通股利 60（中間 30 已付、期末 30 預告）；低＝FY2025 的 45", "股東回饋政策：前一年度營業利益 33% 以上；ROE 目標 15%", IV)
inp("shr_pol", "股東回饋政策（占前一年度營業利益比例；股利與買回合計）", "比率", None, 0.33, None, "Interested-party", fsrc("div.ord"), "模型以普通股利與政策下限孰高計股利；買回另設 bb", IV)
inp("bb", "庫藏股買回（每年）", "¥B", 0.0, 0.0, 30.0, "Assumed", "2025 年買回 96.9；一年期計畫（¥100B）於 2026-01-28 完成；之後未見新計畫（2026-12-07）；2026-08-31 註銷 13.2 百萬股", "規格第 3a 節：計畫完成後不外推；高案＝年 30（佔政策下限的部分）")
sec("E. AI 推論成本（只讀 Tokenomics 快照；公司未揭露，且稱人為決策為主、加速 AI 活用）")
tf, tc, td, tm = (TKI[n]["values"] for n in ("IF_TaskTokFresh", "IF_TaskTokCached", "IF_TaskTokDec", "IF_TaskTokMult"))
def blend(t): return (tf[0] * TKI[f"IF_PriceFresh_{t}"]["values"] + tc[0] * TKI[f"IF_PriceCached_{t}"]["values"] + td[0] * TKI[f"IF_PriceOut_{t}"]["values"]) / (tf[0] + tc[0] + td[0])
inp("chat_tok", "一般聊天每次請求總 token（新鮮＋快取＋decode）", "tok", None, tf[0] + tc[0] + td[0], None, "Derived", f"Tokenomics {TKV} IF_TaskTokFresh／Cached／Dec 第 1 欄加總（快照 {TKFILE}）")
inp("tok_mult", "每個 AI 工具任務的 token 倍數（相對一般聊天）", "倍", tm[1], tm[2], tm[3], "Analogy", f"Tokenomics {TKV} IF_TaskTokMult：0.1 小時任務 {tm[1]:.2f}、0.5 小時任務 {tm[2]:.1f}、2 小時任務 {tm[3]:.1f}", "公司未揭露（未找到）；以 0.5 小時人類任務類比")
inp("ptok", "向模型商購買的 token 市價（依一般聊天的新鮮／快取／輸出 token 比例混合；Luna／Terra／Sol 三層）", "US$/百萬 token", blend("Luna"), blend("Terra"), blend("Sol"), "Analogy", f"Tokenomics {TKV} IF_PriceFresh／Cached／Out（Luna／Terra／Sol）", "選哪一層屬類比；公司未揭露採用何種模型。全成本 IF_FullCostDefault 只是模型商成本下限，不用")
inp("tpd", "每名員工每年 AI 工具任務數", "任務/人年", 200.0, 1500.0, 6000.0, "Assumed", "公司未揭露（未找到）；僅稱『AI の活用を加速』", "承重度低：基準成本占營收約 0.01%")
sec("F. 折現率、目標價規則與相對倍數")
inp("rf", f"無風險利率（日本 10 年期公債，{PXR['date']}）", "比率", None, PXR["value"], None, PXR["tag"], PXR["source"], f"讀 market_params_{PX.DATE}.json；{PXR['note']}")
inp("beta_sa", "Beta：stockanalysis（5 年；本公司來源 1；2026-09-17）", "—", None, fv("beta.sa"), None, "Verified", fsrc("beta.sa"))
inp("beta_inv", "Beta：investing.com（本公司來源 2；2026-12-07）", "—", None, fv("beta.inv"), None, "Verified", fsrc("beta.inv"))
inp("beta_peer", "同業 Beta 中位數（Capcom 0.49、任天堂 0.21、Konami 0.38、Square Enix 0.33、Bandai Namco 0.11、Koei Tecmo 0.28、Take-Two 0.92；只作 Sens 對照）", "—", None, 0.33, None, "Derived", "software_ai/capcom/data/facts_capcom.csv 與研究包（2026-11-29 擷取，沿用未重查）", "DCF 規格第 2 節：β 採本公司兩來源 Blume 調整後中位數；同業中位只列 Sens 案")
inp("beta", "Beta（本公司兩來源各做 Blume 調整〔0.67×原值＋0.33〕後取中位數）", "—", 0.55, "=MEDIAN(0.67*beta_sa+0.33,0.67*beta_inv+0.33)", 1.0, "Derived", "DCF 規格第 2 節；低＝兩來源較低者未調整（0.55）；高＝1.0（市場）")
inp("wacc_adj", "WACC 加減（Sens 用，基準 0）", "pp", -0.01, 0.0, 0.01, "Assumed", "DCF 規格第 4 節：WACC ±1pt")
inp("erp", "股權風險溢酬", "比率", 0.04, 0.05, 0.06, "Assumed", "DCF 規格預設 5%")
inp("g_tv", "永續成長率（RONIC＝WACC）", "比率", 0.01, 0.02, 0.03, "Assumed", "DCF 規格預設 3%、敏感度 2–4%；日圓名目取 2% 並寫明（同日本其他模型）")
inp("tv_alt", "終值方法（0＝NOPAT×(1−g÷RONIC)，基準；1＝替代法 FCFF×(1+g)）", "開關", None, 0.0, None, "Assumed", "DCF 規格第 4 節要求的敏感度案；Sens 以 1 為對照", "本模型無延伸期，替代法與基準不同值，有鑑別力")
inp("w_dcf", "DCF 權重（Comparable 為 1 減本值）", "比率", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節預設各半")
RMSRC = "software_ai/data/relmult_hist/out/nexon.json（groups.all；方法 v2；窗口見檔內 notes）"
inp("cm_adj", "相對倍數 rel_mult（本公司 ÷ 同業中位；PS 與 PSG 兩讀數幾何平均＝geo_base，在本公司 20 季範圍內，不需夾住；低／高＝20 季最低／最高）", "倍", RM["ps_stats"]["min"], min(max(RM["geo_base"], RM["ps_stats"]["min"]), RM["ps_stats"]["max"]), RM["ps_stats"]["max"], "Derived", RMSRC,
    "base_source：" + RM["base_source"] + "。同業 7 家：Capcom、任天堂、Konami、Square Enix、Bandai Namco、Koei Tecmo、Take-Two；Comparable 主腿為 P/S 口徑（G6）")
inp("rm_ps", "PS 相對值讀數（Sens 案 ps_only）", "倍", None, RM["ps_reading"], None, "Derived", RMSRC, "PS＝市值÷TTM 營收；範圍 %.2f–%.2f" % (RM["ps_stats"]["min"], RM["ps_stats"]["max"]))
inp("rm_psg", "PSG 相對值讀數（Sens 案 psg_only）", "倍", None, RM["psg_reading"], None, "Derived", RMSRC, "PSG＝PS÷TTM 營收年增(pt)")
inp("rm_psgm", "PSG 相對值中位數（未乘成長比）", "倍", None, RM["psg_stats"]["median"], None, "Derived", RMSRC, "PSG 讀數＝本值 × 成長比")
inp("rm_gco", "本公司 TTM 營收年增（%s；與同業中位同一季）" % RM["growth_ratio"]["quarter"], "比率", None, RM["growth_ratio"]["company_g"], None, "Derived", RMSRC, "TTM（NTM 未取得）")
inp("rm_gpe", "同業中位 TTM 營收年增（%s）" % RM["growth_ratio"]["quarter"], "比率", None, RM["growth_ratio"]["peer_median_g"], None, "Derived", RMSRC, "%d 家同業有該季資料點（門檻 %d）" % (RM["growth_ratio"]["n_peers"], RM["growth_ratio"]["threshold"]))
inp("rm_gr", "成長比（本公司年增 ÷ 同業中位年增）", "倍", None, RM["growth_ratio"]["value"], None, "Derived", RMSRC, "解釋 PS 與 PSG 兩讀數分歧")
inp("rm_div", "兩讀數分歧度（divergence_gt_30pct＝" + str(RM["divergence_gt_30pct"]) + "）", "比率", None, RM["divergence"], None, "Derived", RMSRC, "超過 30% 要在 README 與 HTML 寫原因")
PPSRC = f"software_ai/data/relmult_hist/out/{PPF}（companies.nexon；Derived：{PXDS} 收盤市值÷最新 TTM 營收；股數與 TTM 營收見 data/px/peer_fundamentals_{PX.DATE}.csv）"
TTMQ = {"CAPCOM": "TTM 營收季末 2026-09-30（共用檔）", "NINTENDO": "TTM 營收季末 2026-09-30", "KONAMI": "TTM 營收 576,810 百萬日圓疑偏高（共用檔標「輸入值疑誤」；照實使用，P/S 可能低估）", "SQUAREENIX": "TTM 營收季末 2026-06-30（9-30 季未收錄）",
        "BANDAINAMCO": "TTM 營收季末 2026-06-30（9-30 季未收錄）", "KOEITECMO": "TTM 營收季末 2026-06-30（9-30 季未收錄）", "TTWO": "TTM 營收口徑與季表加總不一致（共用檔備註，原因未查明）"}
PEERS = (("capc", "Capcom", "CAPCOM"), ("nint", "任天堂", "NINTENDO"), ("kona", "Konami", "KONAMI"), ("sqex", "Square Enix", "SQUAREENIX"), ("bnam", "Bandai Namco", "BANDAINAMCO"), ("koei", "Koei Tecmo", "KOEITECMO"), ("ttwo", "Take-Two", "TTWO"))
for key, nm, tk in PEERS:
    stale = tk in PPG["stale"]
    gaap = "US GAAP" if tk == "TTWO" else "日本會計準則／IFRS（未逐家核對；P/S 不受會計準則差異影響）"
    inp("ps_" + key, f"同業 P/S（TTM）：{nm}（{PXDS}；{gaap}" + ("；逾期" if stale else "") + "）", "倍", None, PPP[tk], None, "Derived", PPSRC, f"價格日 {PXDS}，" + ("逾期" if stale else "未逾期") + f"；{TTMQ[tk]}")
inp("ps_med", "同業 P/S 中位數（七家；Comparable 主腿）", "倍", None, "=MEDIAN(" + ",".join("ps_" + k for k, _, _ in PEERS) + ")", None, "Derived", PPSRC, "資料庫 2026-09-30 季末中位（僅 %d 家有點）為 %.2f（對照案 ps_db）；G7；逾期家數 %d" % (PPG["db_last_quarter"]["n_peers"], PPG["db_last_quarter"]["median"], PPG["n_stale"]))
inp("ps_db", "對照：同業 P/S 資料庫最近一季（2026-09-30）中位數（Sens 案用）", "倍", None, PPG["db_last_quarter"]["median"], None, "Derived", PPSRC, "季末列，僅 %d 家同業有該季資料點，相對現價日逾期" % PPG["db_last_quarter"]["n_peers"])
inp("ps_cp", f"本公司 P/S（TTM；{PXDS}；共用同業檔口徑）", "倍", None, PP["own_ps"], None, "Derived", PPSRC, "共用檔：股數 784.38（2026-06-30 舊值）× 收盤 ÷ TTM 營收 534.85；本模型以 780.1 百萬股與 TTM 535.29 重算約 %.2f（差約 0.4%%，共用檔不得改，照實標示）" % (PXC["close"] * fv("sh.out.div") / fv("ttm.rev")))
inp("tp_wA", "情境權重 A", "比率", None, 0.25, None, "Assumed", "DCF 規格第 3 節預設 25／50／25")
inp("tp_wB", "情境權重 B", "比率", None, 0.50, None, "Assumed", "同上")
inp("tp_wC", "情境權重 C", "比率", None, 0.25, None, "Assumed", "同上")
inp("cons_tp", "賣方平均目標價（19 家；2026-10-06；Q3 決算前，只作對照，不進模型）", "日圓", 2270, fv("cons.tp"), 3600, "Interested-party", fsrc("cons.tp"), "只作對照；低／高＝頁面最低／最高目標價", IV + "；賣方有維持客戶關係與評等立場的誘因")
sec("G. 情境專屬輸入（A 樂觀＝AI 節省高、營收增量高、侵蝕小；B 基準；C 保守）；分化依據＝AI 對人力成本的節省、對營收的增量與 AI 供給增加造成的 ARPPU 與注意力侵蝕")
SCP = (("ai_dev", (0.03, 0.015, 0.005), "AI 工具對人事＋研發成本的年節省率（FY2027 起，每年複利）", "公司稱『AI の活用を加速』、『人を中心に』決策；Embark 稱以更少人力與較低成本完成 AAA 遊戲（二手報導，無數字）；節省幅度未揭露，三情境為假設"),
       ("ai_up", (0.01, 0.003, 0.0), "AI 加速營運與內容更新帶來的營收年增量（FY2027 起，每年複利，占既有營收比）", "公司稱 AI 活用加速、停止 6 個專案並集中資源；增量幅度未揭露，三情境為假設"),
       ("aier", (0.0, 0.005, 0.015), "AI 生成內容增加供給造成的 ARPPU 年侵蝕（FY2027 起）", "AI 降低進入門檻；Nexon 長營運 IP 的 ARPPU 受競品與 UGC 供給壓力，幅度無證據"),
       ("ai_att", (0.0, 0.005, 0.02), "AI 供給增加造成注意力分流：量的年增減少（百分點，FY2027 起）", "同上；以量的年增減少表示，幅度無證據"))
for s_, vals_, nm, ev in SCP:
    for L, v in zip("ABC", vals_):
        inp(f"{s_}_{L}", nm + f"（情境 {L}）", "比率", None, v, None, "Assumed", ev, "分化依據：A 樂觀（節省與增量高、侵蝕低）、C 保守")
SCN = [("scn_aidev", "AI 工具人力成本年節省率", "ai_dev"), ("scn_aiup", "AI 營收年增量", "ai_up"), ("scn_aier", "AI 供給造成 ARPPU 年侵蝕", "aier"), ("scn_aiatt", "AI 供給造成注意力分流", "ai_att"), ("scn_w", "情境權重", "tp_w")]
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
    IN.cell(r, 8, "引用 In 頁 " + "／".join(ks) + "；分化依據：A＝AI 節省與增量高、侵蝕低；C 相反")
    r += 1
for c, w in zip("ABCDEFGHIJ", (14, 60, 14, 12, 12, 12, 16, 70, 60, 40)): IN.column_dimensions[c].width = w
# ================= PL（三情境）=================
YRS = list(range(2023, 2033)); FC = list(range(2026, 2033))
def cl(y): return "CDEFGHIJKL"[y - 2023]
PL["A1"] = "PL — 三情境損益（¥B；IFRS 合併，財報口徑；12 月制，FY2026＝2026-01～12，FY2026E＝9M 實績＋Q4 估）。命題＝依客戶所在地五個地區營收（量的路徑 × ARPPU 定價權 × AI 增量與侵蝕 × 匯率）與人力成本（員工數 × 每人成本 × AI 節省）；地區營收合計＝合併營收。"
PL["A2"] = "AI 淨效果（營業利益 ¥B）＝人事與研發成本節省 ＋ AI 營收增量×(1−變動成本率) −（ARPPU 侵蝕＋注意力分流損失營收）×(1−變動成本率) − 推論成本；推論成本＝員工數 × 每人任務數 × 每任務 token × token 市價（Tokenomics 快照）。FY2026E 的 Q4 為估（Q3 對 Q4 營收比），不錨公司指引。"
HD = 4
hdr(PL, HD, ["項目", "單位"] + [f"FY{y}{'A' if y <= 2025 else 'E'}" for y in YRS])
R = {}; cur = [HD + 1]
def nr():
    x = cur[0]; cur[0] += 1; return x
def row(s, key, label, unit, fn, hist=None, fmt="#,##0.0", bold=False):
    rr = nr(); R[s][key] = rr
    PL.cell(rr, 1, label); PL.cell(rr, 2, unit)
    if bold: PL.cell(rr, 1).font = BOLD
    for y in YRS:
        v = hist(y) if (y <= 2025 and hist) else (fn(y) if y >= 2026 and fn else None)
        if v is not None:
            c = PL[f"{cl(y)}{rr}"]; c.value = v; c.number_format = fmt
    return rr
def ref(s, key, y): return f"{cl(y)}{R[s][key]}"
def qsum(k, cols="CDEF"): return f"SUM(Hist!{cols[0]}{QR[k]}:{cols[-1]}{QR[k]})"
def block(s):
    R[s] = {}
    def FXR_(k, y): return {'kr': ref(s, 'fxk', y), 'jp': '1'}.get(k, ref(s, 'fxu', y))
    PL.cell(nr(), 1, f"情境 {s}").font = BOLD
    P = lambda k, y: ref(s, k, y)
    pv = lambda k, y: ref(s, k, y - 1)
    row(s, "tt", "距 FY2026 年數", "年", lambda y: y - 2026, fmt="0")
    for k, z in R5:
        gexp = lambda y, k=k, att="": f"gL+(g27_{k}-gL)*fade^({P('tt', y)}-1)"
        row(s, "v0" + k, f"量的路徑（無注意力分流對照）：{z}", "¥B", lambda y, k=k: (f"=q9_{k}/1000+q3_{k}/1000*q43_{k}" if y == 2026 else f"={pv('v0' + k, y)}*(1+MAX(gL+(g27_{k}-gL)*fade^({P('tt', y)}-1),-0.5))"))
        row(s, "v" + k, f"量的路徑：{z}", "¥B", lambda y, k=k: (f"={P('v0' + k, y)}" if y == 2026 else f"={pv('v' + k, y)}*(1+MAX(gL+(g27_{k}-gL)*fade^({P('tt', y)}-1)-ai_att_{s},-0.5))"))
    row(s, "pii", "ARPPU 定價權累計係數 (1+pi)^年數", "倍", lambda y: f"=(1+pi)^{P('tt', y)}", hist=lambda y: 1, fmt="0.000")
    row(s, "eri", "AI 供給 ARPPU 侵蝕累計係數 (1−aier)^年數", "倍", lambda y: f"=(1-aier_{s})^{P('tt', y)}", hist=lambda y: 1, fmt="0.000")
    row(s, "upi", "AI 營收增量累計係數 (1+ai_up)^年數", "倍", lambda y: f"=(1+ai_up_{s})^{P('tt', y)}", hist=lambda y: 1, fmt="0.000")
    row(s, "fxk", "韓元傳導係數（韓國地區：krw÷FY2026 營收隱含有效匯率）", "倍", lambda y: ("=1" if y == 2026 else "=krw/krw_26"), hist=lambda y: 1, fmt="0.000")
    row(s, "fxu", "美元傳導係數（中國、北美及歐洲、其他地區：fx÷FY2026 營收隱含有效匯率；USD/JPY 代表）", "倍", lambda y: ("=1" if y == 2026 else "=fx/fx_26"), hist=lambda y: 1, fmt="0.000")
    row(s, "fxc", "外幣成本係數（人事＋研發：1＋外幣成本占比×(krw÷TTM 成本期間平均−1)）", "倍", lambda y: ("=1" if y == 2026 else "=1+fcs*(krw/krw_c-1)"), hist=lambda y: 1, fmt="0.000")
    row(s, "fct", "價格因子（定價權×侵蝕×AI 增量；不含匯率）", "倍", lambda y: f"={P('pii', y)}*{P('eri', y)}*{P('upi', y)}", hist=lambda y: 1, fmt="0.000")
    for k, z in R5:
        row(s, "r_" + k, f"營收：{z}（依客戶所在地）", "¥B", lambda y, k=k: f"={P('v' + k, y)}*{P('fct', y)}*{FXR_(k, y)}", hist=lambda y, k=k: (f"={HC('r_' + k, y)}" if y >= 2024 else None), bold=True)
    segsum = lambda y: "=" + "+".join(P("r_" + k, y) for k, _ in R5)
    row(s, "rev", "合併營收", "¥B", segsum, hist=lambda y: f"={HC('rev', y)}", bold=True)
    row(s, "chk1", "檢查：分部合計 − 合併營收", "¥B", None, hist=lambda y: ("=" + "+".join(P("r_" + k, y) for k, _ in R5) + f"-{HC('rev', y)}" if y >= 2024 else None), fmt="0.000")
    row(s, "rcon", "對照：全體營收＝Σ 量的路徑 × 價格因子 × 匯率係數", "¥B", lambda y: "=" + "+".join(f"{P('v' + k, y)}*{P('fct', y)}*{FXR_(k, y)}" for k, _ in R5), fmt="#,##0.0")
    row(s, "chk2", "檢查：地區營收加總 − 量的路徑 × 因子（恆等式）", "¥B", lambda y: f"=ABS({P('rev', y)}-{P('rcon', y)})", fmt="0.000")
    # 人力成本側
    row(s, "heads", "合併員工數（期末）", "人", lambda y: ("=hc_sep+hd_q4" if y == 2026 else f"={pv('heads', y)}*(1+gh)"), hist=lambda y: (f"={HC('emp', y)}" if y >= 2023 else None), fmt="#,##0")
    row(s, "cph", "每名員工年人事＋研發成本（扣 AI 節省前）", "百萬日圓", lambda y: ("=cph_26" if y == 2026 else f"=cph_26*(1+w)^{P('tt', y)}"), hist=lambda y: (f"=(SUM(Hist!C{QR['c_pers']}:F{QR['c_pers']})+SUM(Hist!C{QR['s_pers']}:F{QR['s_pers']})+SUM(Hist!C{QR['s_rd']}:F{QR['s_rd']}))/{HC('emp', y)}" if y == 2025 else None), fmt="#,##0.00")
    row(s, "aif", "AI 節省累計係數 (1−ai_dev)^年數", "倍", lambda y: f"=(1-ai_dev_{s})^{P('tt', y)}", hist=lambda y: 1, fmt="0.000")
    row(s, "pers0", "人事＋研發成本（無 AI 對照路徑）", "¥B", lambda y: (f"={cl(y)}{cur[0]}" if y == 2026 else f"={P('heads', y)}*{P('cph', y)}*{P('fxc', y)}/1000"))
    row(s, "pers", "人事＋研發成本（員工數 × 每人成本 × AI 節省係數）", "¥B", lambda y: (f"=(q9_c_pers+q9_s_pers+q9_s_rd)/1000+(q4p_c_pers+q4p_s_pers+q4p_s_rd)/1000*{P('heads', y)}/q4p_heads" if y == 2026 else f"={P('pers0', y)}*{P('aif', y)}"),
        hist=lambda y: (f"=({qsum('c_pers')}+{qsum('s_pers')}+{qsum('s_rd')})/1000" if y == 2025 else None), bold=True)
    row(s, "sav", "AI 人力成本節省（增量；無 AI 對照路徑 − 實際）", "¥B", lambda y: f"={P('pers0', y)}-{P('pers', y)}")
    row(s, "ero", "AI 供給 ARPPU 侵蝕損失營收", "¥B", lambda y: f"={P('rev', y)}*(1/{P('eri', y)}-1)")
    row(s, "att", "AI 供給注意力分流損失營收（量的路徑差 × 因子）", "¥B", lambda y: "=" + "+".join(f"({P('v0' + k, y)}-{P('v' + k, y)})*{P('fct', y)}*{FXR_(k, y)}" for k, _ in R5))
    row(s, "upl", "AI 營收增量（營收 × (1 − 1÷AI 增量係數)）", "¥B", lambda y: f"={P('rev', y)}*(1-1/{P('upi', y)})")
    row(s, "roy", "權利金", "¥B", lambda y: (f"=(q9_c_roy)/1000+IF(q4s=1,(q4p_c_roy)/q4p_rev*({P('rev', y)}-q9_rev/1000),q4_vc*(q4p_c_roy)/q4_vp)" if y == 2026 else f"=roy_r*{P('rev', y)}"), hist=lambda y: (f"={qsum('c_roy')}/1000" if y == 2025 else None))
    row(s, "pay", "支付手續費", "¥B", lambda y: (f"=(q9_s_pay)/1000+IF(q4s=1,(q4p_s_pay)/q4p_rev*({P('rev', y)}-q9_rev/1000),q4_vc*(q4p_s_pay)/q4_vp)" if y == 2026 else f"=pay_r*{P('rev', y)}"), hist=lambda y: (f"={qsum('s_pay')}/1000" if y == 2025 else None))
    row(s, "adv", "廣告宣傳費", "¥B", lambda y: (f"=(q9_s_adv)/1000+IF(q4s=1,(q4p_s_adv)/q4p_rev*({P('rev', y)}-q9_rev/1000),q4_vc*(q4p_s_adv)/q4_vp)" if y == 2026 else f"=adv_r*{P('rev', y)}"), hist=lambda y: (f"={qsum('s_adv')}/1000" if y == 2025 else None))
    row(s, "ocs", "營業成本其他項目", "¥B", lambda y: (f"=(q9_c_oth)/1000+IF(q4s=1,(q4p_c_oth)/q4p_rev*({P('rev', y)}-q9_rev/1000),q4_vc*(q4p_c_oth)/q4_vp)" if y == 2026 else f"=oc_r*{P('rev', y)}"), hist=lambda y: (f"={qsum('c_oth')}/1000" if y == 2025 else None))
    row(s, "osg", "銷管費其他項目（折舊攤銷＋其他）", "¥B", lambda y: (f"=(q9_s_dep+q9_s_oth)/1000+IF(q4s=1,(q4p_s_dep+q4p_s_oth)/q4p_rev*({P('rev', y)}-q9_rev/1000),q4_vc*(q4p_s_dep+q4p_s_oth)/q4_vp)" if y == 2026 else f"=osg_r*{P('rev', y)}"), hist=lambda y: (f"=({qsum('s_dep')}+{qsum('s_oth')})/1000" if y == 2025 else None))
    row(s, "inf", "AI 推論成本（全體員工使用 AI 工具）", "¥B", lambda y: f"={P('heads', y)}*tpd*chat_tok*tok_mult*ptok/1000000*fx_spot/1000000000", fmt="#,##0.0000")
    row(s, "onet", "其他收益淨額（其他收益 − 其他費用）", "¥B", lambda y: ("=(q9_oinc-q9_oexp)/1000+onet/4" if y == 2026 else "=onet"), hist=lambda y: (f"={HC('oinc', y)}-{HC('oexp', y)}" if y >= 2024 else None))
    row(s, "ain", "AI 淨效果（營業利益；節省＋增量×(1−變動成本率)−侵蝕×(1−變動成本率)−推論成本）", "¥B",
        lambda y: f"={P('sav', y)}+({P('upl', y)}-{P('ero', y)}-{P('att', y)})*(1-roy_r-pay_r-adv_r)-{P('inf', y)}", bold=True)
    row(s, "inf_r", "推論成本占營業成本", "比率", lambda y: None, fmt="0.000%")
    row(s, "cogs", "營業成本", "¥B", lambda y: f"={P('roy', y)}+cos_pk*{P('pers', y)}+{P('ocs', y)}+{P('inf', y)}", hist=lambda y: (f"={HC('cogs', y)}" if y >= 2024 else None))
    row(s, "gp", "毛利", "¥B", lambda y: f"={P('rev', y)}-{P('cogs', y)}", hist=lambda y: (f"={P('rev', y)}-{P('cogs', y)}" if y >= 2024 else None))
    row(s, "opx", "營業費用（銷管費扣其他收益淨額）", "¥B", lambda y: f"=(1-cos_pk)*{P('pers', y)}+{P('pay', y)}+{P('adv', y)}+{P('osg', y)}-{P('onet', y)}", hist=lambda y: (f"={P('gp', y)}-{HC('oi', y)}" if y >= 2024 else None))
    row(s, "oi", "營業利益", "¥B", lambda y: f"={P('gp', y)}-{P('opx', y)}", hist=lambda y: (f"={HC('oi', y)}" if y >= 2023 else None), bold=True)
    row(s, "non", "金融損益等（營業外淨額）", "¥B", lambda y: ("=(q9_fin_i-q9_fin_c)/1000+nonop/4" if y == 2026 else "=nonop"), hist=lambda y: f"={HC('pti', y)}-{HC('oi', y)}" if y >= 2023 else None)
    row(s, "pti", "稅前利益", "¥B", lambda y: (f"=q9_pti/1000+({P('oi', y)}-q9_oi/1000)+nonop/4" if y == 2026 else f"={P('oi', y)}+{P('non', y)}"), hist=lambda y: f"={HC('pti', y)}")
    row(s, "tax", "所得稅（含非控制權益，微小）", "¥B", lambda y: (f"=q9_tax/1000+MAX(0,{P('pti', y)}-q9_pti/1000)*te" if y == 2026 else f"=MAX(0,{P('pti', y)})*te"), hist=lambda y: (f"={HC('pti', y)}-{HC('ni', y)}" if y in (2024, 2025) else None))
    row(s, "ni", "歸屬母公司淨利", "¥B", lambda y: (f"=q9_ni/1000+({P('pti', y)}-q9_pti/1000)-({P('tax', y)}-q9_tax/1000)" if y == 2026 else f"={P('pti', y)}-{P('tax', y)}"), hist=lambda y: f"={HC('ni', y)}", bold=True)
    row(s, "sh", "流通股數（年底）", "百萬股", lambda y: ("=sh_now" if y == 2026 else f"={pv('sh', y)}-bb/(px*1.05^{P('tt', y)})"), fmt="#,##0.00")
    row(s, "eps", "EPS（日圓）", "日圓", lambda y: (f"={P('ni', y)}*1000/((3*q9_ni*1000/{fv('m9.eps.26')}/1000*1000/1000+sh_now)/4)".replace(f"*1000/{fv('m9.eps.26')}/1000*1000/1000", f"/{fv('m9.eps.26')}") if y == 2026 else f"={P('ni', y)}*1000/(({pv('sh', y)}+{P('sh', y)})/2)"), hist=lambda y: (f"={HC('eps', y)}" if y >= 2023 else None), fmt="#,##0.0")
    row(s, "dps", "每股股利（日圓；普通股利，不含 FY2026 特別股利 415）", "日圓", lambda y: ("=dps_reg" if y == 2026 else f"=MAX(dps_reg,shr_pol*{pv('oi', y)}*1000/{pv('sh', y)})"), hist=lambda y: (f"={HC('dps', y)}" if y >= 2023 else None), fmt="#,##0.0")
    row(s, "div", "股利支出（普通股利）", "¥B", lambda y: f"={P('dps', y)}*{P('sh', y)}/1000")
    fcfx = lambda y, s=s: f"(dan_r-capex_r)*{ref(s, 'rev', y)}-nwc_k*({ref(s, 'rev', y)}-{ref(s, 'rev', y - 1)})"
    row(s, "fcf", "自由現金流（淨利＋折舊攤銷 − 資本支出 − 營運資金增加）", "¥B", lambda y: f"={P('ni', y)}+{fcfx(y)}")
    row(s, "fcfd", "自由現金流扣股利", "¥B", lambda y: f"={P('fcf', y)}-{P('div', y)}", bold=True)
    row(s, "nopat", "NOPAT（營業利益扣未計股票薪酬後；虧損年度不認列稅盾）", "¥B", lambda y: f"=({P('oi', y)}-sbc_r*{P('rev', y)})-MAX(0,{P('oi', y)}-sbc_r*{P('rev', y)})*te")
    row(s, "fcff", "FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加）", "¥B", lambda y: f"={P('nopat', y)}+{fcfx(y)}", bold=True)
    only26 = lambda f: (lambda y: f if y == 2026 else None)
    row(s, "h2rev", "FY2026 Q4 營收（評價日後；全年模型值減 9M 實績）", "¥B", only26(f"={P('rev', 2026)}-q9_rev/1000"))
    row(s, "h2oi", "FY2026 Q4 營業利益（全年模型值減 9M 實績）", "¥B", only26(f"={P('oi', 2026)}-q9_oi/1000"))
    row(s, "h2nopat", "FY2026 Q4 NOPAT", "¥B", only26(f"={P('h2oi', 2026)}-MAX(0,{P('h2oi', 2026)})*te"))
    row(s, "h2fcff", "FY2026 Q4 FCFF（DCF 評價日後第一欄；營運資金按 Q4 營收對 2025Q4 的增量）", "¥B", only26(f"={P('h2nopat', 2026)}+(dan_r-capex_r)*{P('h2rev', 2026)}-nwc_k*({P('h2rev', 2026)}-q4p_rev/1000)"), bold=True)
    for y in FC: PL[f"{cl(y)}{R[s]['inf_r']}"] = f"={P('inf', y)}/{P('cogs', y)}"; PL[f"{cl(y)}{R[s]['inf_r']}"].number_format = "0.000%"
    cur[0] += 1
for s in "ABC": block(s)
PL.cell(cur[0], 1, "標準損益表（情境 B 基準；IFRS 合併，財報口徑；FY2026E＝9M 實績＋Q4 估；歷史 EPS 為基本 EPS）").font = BOLD; cur[0] += 1
IX = {}
def isr(key, label, unit, f, fmt="#,##0.0"):
    rr = cur[0]; cur[0] += 1; IX[key] = rr; PL.cell(rr, 1, label); PL.cell(rr, 2, unit)
    for y in YRS:
        v = f(y)
        if v is not None: PL[f"{cl(y)}{rr}"] = v; PL[f"{cl(y)}{rr}"].number_format = fmt
def pb(k, y): return ref("B", k, y)
isr("rev", "營收", "¥B", lambda y: f"={pb('rev', y)}")
isr("yoy", "營收年增率（YoY）", "比率", lambda y: (f"={pb('rev', y)}/{pb('rev', y - 1)}-1" if y > 2023 else f"={pb('rev', 2023)}/{HC('rev', 2022)}-1"), "0.0%")
isr("cogs", "營業成本（COGS）", "¥B", lambda y: (f"={pb('cogs', y)}" if y >= 2024 else None))
isr("gp", "毛利", "¥B", lambda y: (f"={pb('gp', y)}" if y >= 2024 else None))
isr("gm", "毛利率", "比率", lambda y: (f"={pb('gp', y)}/{pb('rev', y)}" if y >= 2024 else None), "0.0%")
isr("opx", "營業費用", "¥B", lambda y: (f"={pb('opx', y)}" if y >= 2024 else None))
isr("oi", "營業利益", "¥B", lambda y: f"={pb('oi', y)}")
isr("opm", "營業利益率", "比率", lambda y: f"={pb('oi', y)}/{pb('rev', y)}", "0.0%")
isr("non", "其他收入（淨額；營業外：金融損益等）", "¥B", lambda y: f"={pb('non', y)}")
isr("pti", "稅前利益", "¥B", lambda y: f"={pb('pti', y)}")
isr("tax", "所得稅（含非控制權益）", "¥B", lambda y: (f"={pb('tax', y)}" if y >= 2024 else None))
isr("ni", "稅後淨利（歸屬母公司）", "¥B", lambda y: f"={pb('ni', y)}")
isr("nm", "淨利率", "比率", lambda y: f"={pb('ni', y)}/{pb('rev', y)}", "0.0%")
isr("eps", "EPS（日圓；預測以流通股數計，選擇權稀釋約 0.5%）", "日圓", lambda y: f"={pb('eps', y)}")
PL.cell(cur[0], 1, "比率區").font = BOLD; IX["ratio"] = cur[0]; cur[0] += 1
isr("niy", "淨利年增率", "比率", lambda y: (f"={pb('ni', y)}/{pb('ni', y - 1)}-1" if y > 2023 else f"={pb('ni', 2023)}/{HC('ni', 2022)}-1"), "0.0%")
cur[0] += 1
PL.cell(cur[0], 1, "分部加總與核對（三情境取絕對值最大者，應為 0）").font = BOLD; cur[0] += 1
CK1 = cur[0]; CK2 = cur[0] + 1
for rr, lab, k in ((CK1, "檢查：分部合計 − 合併營收", "chk1"), (CK2, "檢查：地區營收加總 − 量的路徑 × 因子（恆等式）", "chk2")):
    PL.cell(rr, 1, lab); PL.cell(rr, 2, "¥B")
    for y in YRS:
        if (k == "chk1" and y >= 2026) or (k == "chk1" and y == 2023): PL[f"{cl(y)}{rr}"] = 0
        elif k == "chk2" and y <= 2025: PL[f"{cl(y)}{rr}"] = 0
        else: PL[f"{cl(y)}{rr}"] = "=MAX(" + ",".join(f"ABS({ref(s, k, y)})" for s in "ABC") + ")"
        PL[f"{cl(y)}{rr}"].number_format = "0.000"
cur[0] += 3
PL.column_dimensions["A"].width = 66; PL.column_dimensions["B"].width = 10
for y in YRS: PL.column_dimensions[cl(y)].width = 11
# ---- CF：收支關卡 ----
CF["A1"] = "CF — 收支關卡（自由現金流扣股利，FY2027–FY2031 合計；原則第 10 節第 55、63 條）。口徑：淨利＋折舊攤銷 − 資本支出 − 營運資金增加，扣普通股利；庫藏股買回另列不扣；FY2026 特別股利 415 日圓（約 3,240 億日圓（說明資料圖示 324.2 十億日圓））已於評價日資產負債表列為應付，不在 FY2027–31 期間。"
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
CF.cell(GATE + 6, 1, "最低年末現金：不適用（無借款；基準不模擬現金餘額，現金 cash_0 為評價日值，已含待付特別股利）；期間最大單年新增舉債：無")
CF.column_dimensions["A"].width = 70
# ================= Val =================
VR = {}; vcur = [4]
VA["A1"] = "Val — 估值：DCF（FCFF，明確期到 FY2032，評價日 2026-09-30，FY2026 Q4 單獨一欄，期中折現）與 Comparable（同業 P/S 中位 × rel_mult × 目標日 TTM 營收，G6 主腿）各半；三情境依 In 頁權重加權。金額 ¥B，每股日圓。"
VA["A2"] = "目標時點＝股價基準日＋12 個月；DCF 值由評價日以股權成本推到目標時點並扣期間內除息股利；上檔空間為持有期間（現價日起 12 個月）價差，不是年化報酬。股權價值已扣已宣告未支付的特別股利 415 日圓（現價為除息後）。"
VA["A3"] = "三情境差異只在 AI 人力成本節省、AI 營收增量、ARPPU 侵蝕與注意力分流；DCF 與 Comparable 落差分解見下方。企業價值 ≤ 0 時每股價值以企業價值下限 0 計（G9），原始讀數照列。"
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
vr("wacc", "WACC（無借款，權重全為股權；含 wacc_adj）", "=B%d+wacc_adj" % VR["ke"], fmt="0.00%", note="kd 不適用：無借款；租賃負債 31.6 十億日圓占股權市值約 1%，略")
vr("ronic", "RONIC（＝WACC，新投資價值中性）", "=B%d" % VR["wacc"], fmt="0.00%")
vr("stub", "評價日到 FY2026 年底（2026-12-31）的年數", "=(DATE(2026,12,31)-val_date)/365", fmt="0.000")
vr("ytp", "評價日到目標時點的年數", "=(tp_date-val_date)/365", fmt="0.000")
W_, KE, ST, YT, G = f"$B${VR['wacc']}", f"$B${VR['ke']}", f"$B${VR['stub']}", f"$B${VR['ytp']}", "g_tv"
def pvx(s):
    t = [f"PL!{ref(s, 'h2fcff', 2026)}/(1+{W_})^({ST}/2)"]
    for y in range(2027, 2033): t.append(f"PL!{ref(s, 'fcff', y)}/(1+{W_})^({ST}+{y - 2027}+0.5)")
    return "=" + "+".join(t)
vr("pvx", "明確期 FCFF 現值（評價日後到 FY2026 年底＝Q4 單獨一欄，用模型 Q4 損益；FY2027 起整年）", *v3(pvx), fmt="#,##0.0", note="DCF 規格第 1 節：評價日後未滿一年的期間單獨一欄；Q4 FCFF＝PL 頁 h2fcff（全年模型值減 9M 實績）；期中折現")
vr("tv", "終值 FY2033：NOPAT×(1−g÷RONIC)÷(WACC−g)；tv_alt＝1 時用 FCFF×(1+g)÷(WACC−g)", *v3(lambda s: f"=IF(tv_alt=1,PL!{ref(s, 'fcff', 2032)}*(1+{G})/({W_}-{G}),PL!{ref(s, 'nopat', 2032)}*(1+{G})*(1-{G}/$B${VR['ronic']})/({W_}-{G}))"), fmt="#,##0.0")
vr("pvtv", "終值現值（折現年數＝評價日到 FY2032 年底）", *v3(lambda s: f"={CC(s)}{VR['tv']}/(1+{W_})^({ST}+6)"), fmt="#,##0.0", note="永續價值視為最後預測年度年底價值，折現到年底（G14 第 2 節第 3 條）")
vr("tvyr", "終值折現年數量測：公式年數（Q4 欄長度＋6）vs 評價日到 FY2032 年底的實際年數（÷365）；差", "=B%d+6" % VR["stub"], "=(DATE(2032,12,31)-val_date)/365", "=B%d-C%d" % (vcur[0], vcur[0]), fmt="0.000", note="B＝公式年數、C＝實際年數、D＝差（年；來自閏日）；兩者相同至千分位，不修改")
vr("ev", "企業價值 EV（原始讀數）", *v3(lambda s: f"={CC(s)}{VR['pvx']}+{CC(s)}{VR['pvtv']}"), fmt="#,##0.0")
vr("evu", "企業價值（下限 0；G9）", *v3(lambda s: f"=MAX(0,{CC(s)}{VR['ev']})"), fmt="#,##0.0", note="原則第 56 條：情境 EV ≤ 0 時以 0 計；本模型三情境原始讀數皆為正時與上列相同")
vr("tvsh", "終值占 EV", *v3(lambda s: f'=IF({CC(s)}{VR["ev"]}>0,{CC(s)}{VR["pvtv"]}/{CC(s)}{VR["ev"]},"N/M")'), fmt="0.0%", note="分母≤0 顯示 N/M")
vr("eq", "股權價值＝EV（下限 0）＋現金與其他存款＋非營業權益投資 − 租賃 − 借款 − 非控制權益 − 已宣告未支付特別股利", *v3(lambda s: f"={CC(s)}{VR['evu']}+cash_0+inv_v-fin_lease-debt_0-mi_0-div_pay"), fmt="#,##0.0")
vr("ps0", "DCF 每股價值（評價日；÷稀釋股數）", *v3(lambda s: f"={CC(s)}{VR['eq']}*1000/sh_dil"), fmt="#,##0")
vr("dcf", "DCF 目標價（推到目標時點、扣期間內除息股利）", *v3(lambda s: f"=MAX(0,{CC(s)}{VR['ps0']}*(1+{KE})^{YT}-dps_tgt)"), fmt="#,##0", note="期間內除息：FY2026 期末 30、FY2027 中間 30（公司公告的年度水準）；v0.1 用 45")
vr("tvck", "終值假設是否自洽（DCF 規格 v1.1 檢查列）：終端年（FY2032）EBIT 為正且情境企業價值排序 A≥B≥C", '=IF(AND(PL!%s>0,PL!%s>0,PL!%s>0,B%d>=C%d,C%d>=D%d),"自洽","終值假設不自洽：該情境 DCF 不作估值依據")' % (ref("A", "oi", 2032), ref("B", "oi", 2032), ref("C", "oi", 2032), VR["ev"], VR["ev"], VR["ev"], VR["ev"]), fmt="@", note="只標示、不擋建置；成品與 HTML 估值章同步標示")
vr("tvfc", "終端年 FCFF ÷ NOPAT（情境 A／B／C）與 1−g÷RONIC 對照（v1.1；本模型無延伸期，既有現象不處理）", *v3(lambda s: f"=PL!{ref(s, 'fcff', 2032)}/PL!{ref(s, 'nopat', 2032)}"), fmt="0.000", note="終值隱含值 1−g÷RONIC＝見下一列")
vr("tvfc2", "終值隱含 FCFF ÷ NOPAT＝1−g÷RONIC", "=1-%s/B%d" % (G, VR["ronic"]), fmt="0.000")
vr("pm", "Comparable 倍數：同業 P/S 中位數（七家；TTM；價格日皆 " + PXDS + "，逾期 " + str(PPG["n_stale"]) + " 家）×相對倍數 rel_mult（cm_adj）", "=ps_med*cm_adj", fmt="0.00", note="P/S 為股權口徑（不加淨現金、不扣債務；市值已只含歸屬股東部分，非控制權益不再扣）；與 PS／PSG 相對值同口徑（G6）")
vr("f_ttm", "目標時點 TTM 權重 f（目標時點所在會計年度已過的比例）", "=(tp_date-DATE(YEAR(tp_date)-1,12,31))/(DATE(YEAR(tp_date),12,31)-DATE(YEAR(tp_date)-1,12,31))", fmt="0.000", note="12 月制：TTM＝f×所在年度營收＋(1−f)×前一年度營收（換價時自動換年度）")
vr("ttm", "目標時點 TTM 營收（相鄰會計年度依日數加權；目標時點＝tp_date）", *v3(lambda s: f"=$B${VR['f_ttm']}*INDEX(PL!$C${R[s]['rev']}:$L${R[s]['rev']},YEAR(tp_date)-2022)+(1-$B${VR['f_ttm']})*INDEX(PL!$C${R[s]['rev']}:$L${R[s]['rev']},YEAR(tp_date)-2023)"), fmt="#,##0.0", note="¥B（G7 第 4 條）")
vr("evc", "Comparable 股權價值＝P/S 倍數×目標時點 TTM 營收（市值口徑，不扣非控制權益）", *v3(lambda s: f"=$B${VR['pm']}*{CC(s)}{VR['ttm']}"), fmt="#,##0.0")
vr("comp", "Comparable 目標價（股權價值 ÷ 評價日基本流通股數 sh_now；同業 P/S 也用基本股數）", *v3(lambda s: f"={CC(s)}{VR['evc']}*1000/sh_now"), fmt="#,##0")
vr("tps", "各情境加權目標價（w_dcf×DCF＋(1−w_dcf)×Comparable）", *v3(lambda s: f"=w_dcf*{CC(s)}{VR['dcf']}+(1-w_dcf)*{CC(s)}{VR['comp']}"), fmt="#,##0")
vr("wts", "情境權重 A／B／C", "=tp_wA", "=tp_wB", "=tp_wC", fmt="0%")
SP = lambda k: "=SUMPRODUCT(B%d:D%d,B%d:D%d)" % (VR[k], VR[k], VR["wts"], VR["wts"])
vr("tpdcf", "DCF 目標價（情境加權）", SP("dcf"), fmt="#,##0")
vr("tpcomp", "Comparable 目標價（情境加權）", SP("comp"), fmt="#,##0")
vr("tp", "加權目標價（DCF 與 Comparable 加權；目標時點 12 個月）", SP("tps"), fmt="#,##0")
vr("cons", "市場共識目標價（19 家平均；S&P Global 經 stockanalysis，2026-10-06，Q3 決算前）", "=cons_tp", fmt="#,##0")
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
    k = _SJ.get("kreq", {}); ps = _SJ.get("rel_ps_only|高", {}).get("tp"); pg = _SJ.get("rel_psg_only|低", {}).get("tp")
    if not (k and ps and pg): return ""
    d = lambda v, f: ("—" if v is None else f % v)
    out = "成立條件（Sens 整本重算反解）："
    parts = []
    for var, lab, base, fm in (("g27_kr", "FY2027 韓國量的年增", "3%", "%.1f%%"), ("pi", "ARPPU 定價權 pi", "0%", "%+.1f%%"), ("fx", "USD/JPY fx", "約 161", "%.1f")):
        kk = k.get(var, {})
        sc = 100 if fm.endswith("%%") else 1
        up_, dn_, px_ = kk.get("up"), kk.get("down"), kk.get("px")
        parts.append(f"{lab}（基準 {base}）：目標價＝現價需 " + (fm % ((px_ or 0) * sc) if px_ is not None else "—") + "、評等升一級（上檔 +25%）需 " + (fm % (up_ * sc) if up_ is not None else "—") + "、降一級（−25%）需 " + (fm % (dn_ * sc) if dn_ is not None else "—"))
    return out + "；".join(parts) + f"。相對倍數只用 PS 讀數時加權目標價 {ps:,.0f}、只用 PSG 讀數 {pg:,.0f}；重判觸發＝加權目標價越過現行評等邊界（現價×0.75 或 ×1.25）。"
COND = _cond()
# 並列結果：Comparable 對相對倍數為線性，換一個相對倍數只要按比例縮放；欄位＝加權目標價／上檔空間／評等
for _k, _lab, _x in (("alt_ps", "並列：相對倍數只用 PS 讀數（20 季中位數）", "rm_ps"), ("alt_cur", "並列：相對倍數用本公司現行值（ps_cp ÷ ps_med）", "ps_cp/ps_med")):
    vr(_k, _lab + "｜目標價｜上檔空間｜評等", "=w_dcf*B%d+(1-w_dcf)*B%d*(%s)/cm_adj" % (VR["tpdcf"], VR["tpcomp"], _x), "=B%d/B%d-1" % (vcur[0], VR["px"]), "=" + recf("C%d" % vcur[0]), fmt="#,##0", note="只作對照，不進加權目標價")
    VA.cell(VR[_k], 3).number_format = "0.0%"
vr("dist", "距最近評等邊界（百分點；<5 要揭露）", "=MIN(ABS(B%d-0.5),ABS(B%d-0.25),ABS(B%d+0.25),ABS(B%d+0.5))*100" % ((VR["up"],) * 4), fmt="0.0", note=COND)
def pvab(sc):
    t = [f"sbc_ab*PL!{ref(sc, 'h2rev', 2026)}/(1+{W_})^({ST}/2)"]
    for y in range(2027, 2033): t.append(f"sbc_ab*PL!{ref(sc, 'rev', y)}/(1+{W_})^({ST}+{y - 2027}+0.5)")
    t.append(f"sbc_ab*PL!{ref(sc, 'rev', 2032)}*(1+{G})/({W_}-{G})/(1+{W_})^({ST}+6)")
    return "=" + "+".join(t)
vr("pvab", "SBC 加回對照：股票薪酬加回的現值（FY2026 Q4 到終值；sbc_ab×營收；終值為永續年金，不乘稅盾）", *v3(pvab), fmt="#,##0.00", note="只作對照，不進加權目標價；sbc_ab 為實測（FY2025 權益交割型 0.93%）")
vr("dcfs", "DCF 每股目標價（股票薪酬加回；對照）", *v3(lambda s: f"=MAX(0,(({CC(s)}{VR['eq']}+{CC(s)}{VR['pvab']})*1000/sh_dil)*(1+{KE})^{YT}-dps_tgt)"), fmt="#,##0", note="同 DCF 目標價的推算方式，EV 加上加回現值")
vr("ps0s", "DCF 每股價值（股票薪酬加回；評價日；對照）", *v3(lambda s: f"=({CC(s)}{VR['eq']}+{CC(s)}{VR['pvab']})*1000/sh_dil"), fmt="#,##0")
vr("tpdcfs", "DCF 目標價（股票薪酬加回；情境加權；對照，不進加權目標價）", SP("dcfs"), fmt="#,##0")
vr("sbcd", "  加回後比 DCF 目標價多（日圓）", "=B%d-B%d" % (VR["tpdcfs"], VR["tpdcf"]), fmt="#,##0.0", note="sbc_ab 為實測值；差距僅供對照")
vr("gap", "落差分解（情境 B）：DCF 目標價 − Comparable 目標價", "=C%d-C%d" % (VR["dcf"], VR["comp"]), fmt="#,##0", note="分解項皆為每股日圓、情境 B；符號約定見各列說明；核對列＝0")
vr("gap_t", "  時點與股利：DCF 由評價日推到目標時點並扣股利的增減", "=C%d-C%d" % (VR["dcf"], VR["ps0"]), fmt="#,##0")
vr("mdcf", "  DCF 隱含 P/S（DCF 股權價值 ÷ 目標時點 TTM 營收；對照，不進分解）", "=C%d/C%d" % (VR["eq"], VR["ttm"]), fmt="0.00")
VR["gap_m"] = vcur[0]; VR["gap_s"] = vcur[0] + 1; VR["gap_nc"] = vcur[0] + 2; VR["gap_rr"] = vcur[0] + 3
KP_ = "C%d*1000/sh_now" % VR["ttm"]
vr("gap_m", "  倍數（EV 口徑、以本公司現行 P/S 計）：(DCF 企業價值 − 現行 P/S×TTM 營收)÷股數，已加回股票薪酬；＝(EV−Comparable P/S×TTM)÷股數＋股票薪酬項＋相對倍數重估", "=C%d*1000/sh_dil-B%d*C%d*1000/sh_now+B%d" % (VR["evu"], VR["pm"], VR["ttm"], VR["gap_s"]) + "+B%d" % VR["gap_rr"], fmt="#,##0",
   note="口徑：P/S 主腿是股權口徑，不扣股票薪酬、不加淨現金、不扣非控制權益，除以基本股數；DCF 腿的 EV 另加淨現金（見下列）")
vr("gap_s", "  股票薪酬項：加回版 DCF 目標價 − 標準 DCF 目標價（情境 B；標準 DCF 的 NOPAT 已扣股票薪酬，P/S 主腿的同業倍數不扣；在落差中以負號計入）", "=C%d-C%d" % (VR["dcfs"], VR["dcf"]), fmt="#,##0.0", note="sbc_ab 為實測近似（區間見 In、Recon 第 5 節）；不進加權目標價")
vr("gap_nc", "  淨現金項：DCF 股權價值加淨現金（現金與其他存款＋非營業權益投資−租賃−借款−非控制權益−已宣告特別股利），P/S 主腿不加；＝淨現金÷評價日稀釋股數", "=(cash_0+inv_v-fin_lease-debt_0-mi_0-div_pay)*1000/sh_dil", fmt="#,##0", note="評價日值，未乘 (1+ke)；非控制權益只在 DCF 腿扣")
vr("gap_rr", "  相對倍數重估：Comparable 由現行相對倍數（現行 P/S ÷ 同業中位）回到 rel_mult 所致的 Comparable 目標價變動（情境 B；在落差中以負號計入，即 Comparable 變低、落差變大）", "=(B%d-ps_cp)*%s" % (VR["pm"], KP_), fmt="#,##0", note="＝(同業 P/S 中位×rel_mult − 本公司現行 P/S)×目標時點 TTM 營收÷股數")
vr("gap_c", "  分解核對（時點＋倍數＋淨現金−股票薪酬−相對倍數重估−落差，應為 0）", "=B%d+B%d+B%d-B%d-B%d-B%d" % (VR["gap_t"], VR["gap_m"], VR["gap_nc"], VR["gap_s"], VR["gap_rr"], VR["gap"]), fmt="0.000", note="恆等式：落差＝時點＋(EV−Comparable P/S×TTM)÷股數＋淨現金÷股數，其餘項互相抵銷")
vr("cur", f"本公司現行 P/S（{PXDS}）", "=ps_cp", fmt="0.00", note="TTM P/S；共用同業檔口徑，與同業 P/S 同一價格日")
vr("rel", "現行倍數 ÷ 同業 P/S 中位數（本公司現行相對值；對照 rel_mult）", "=ps_cp/ps_med", fmt="0.00", note="與 rel_mult（歷史 PS／PSG 讀數）並列")
vr("stale", "同業倍數日期（逾期標示）", f'="P/S：七家同業皆 {PXDS}（逾期 {PPG["n_stale"]} 家，未逾期）；TTM 營收季末：Capcom、任天堂 2026-09-30，Konami 疑偏高，Square Enix、Bandai Namco、Koei Tecmo 2026-06-30；對照案資料庫季末 2026-09-30（僅 {PPG["db_last_quarter"]["n_peers"]} 家同業有點，逾期）"', fmt="@")
VA.column_dimensions["A"].width = 80; VA.column_dimensions["E"].width = 80
for c in "BCD": VA.column_dimensions[c].width = 14
# ================= RevDCF =================
RV["A1"] = "RevDCF — 反向 DCF：現價隱含什麼（情境 B 路徑；FY2027–FY2032 營業利益率統一一個值，其餘不變；封閉解，FCFF 對營業利益線性）"
RV["A2"] = "把現價折回評價日得到市場隱含 EV，反解 FY2027–FY2032 統一營業利益率。反解值是「目標價＝現價」的點，不是評等門檻。"
RVR = {}
def rv(key, label, f, fmt="#,##0.00", note=""):
    rr = 4 + len(RVR); RVR[key] = rr; RV.cell(rr, 1, label); RV.cell(rr, 2, f).number_format = fmt
    if note: RV.cell(rr, 3, note)
    return rr
W = f"Val!$B${VR['wacc']}"; S_ = f"Val!$B${VR['stub']}"
def dfa(y): return f"(1+{W})^({S_}+{y - 2027}+0.5)"
rv("evreq", "市場隱含 EV（現價市值折回評價日 − 現金與其他存款 − 非營業權益投資＋租賃＋借款＋非控制權益＋已宣告特別股利）", f"=(px*sh_dil/1000)/(1+Val!$B${VR['ke']})^((px_date-val_date)/365)-cash_0-inv_v+fin_lease+debt_0+mi_0+div_pay", "#,##0.0", "¥B；現價為除息後，故加回特別股利；未扣期間股利（略高估隱含 EV 約一次股利）")
rv("c1", "每 1.00 營業利益率的現值（FY2027–FY2032＋終值）", "=" + "+".join(f"PL!{ref('B', 'rev', y)}*(1-te)/{dfa(y)}" for y in range(2027, 2033)) + f"+PL!{ref('B', 'rev', 2032)}*(1+g_tv)*(1-te)*(1-g_tv/Val!$B${VR['ronic']})/({W}-g_tv)/(1+{W})^({S_}+6)", "#,##0.0")
rv("pvoi", "模型 FY2027–FY2032 營業利益相關現值（含終值；基準終值法）", "=" + "+".join(f"(PL!{ref('B', 'oi', y)}-sbc_r*PL!{ref('B', 'rev', y)})*(1-te)/{dfa(y)}" for y in range(2027, 2033)) + f"+PL!{ref('B', 'nopat', 2032)}*(1+g_tv)*(1-g_tv/Val!$B${VR['ronic']})/({W}-g_tv)/(1+{W})^({S_}+6)", "#,##0.0", "tv_alt＝0 時與 Val 頁一致；稅以 (1−te) 近似，營業利益為正時精確")
rv("rest", "其餘現值（FY2026 Q4 與折舊、資本支出、營運資金；情境 B 的 EV 減上列）", f"=Val!$C${VR['ev']}-B{4 + 2}", "#,##0.0")
rv("m1", "現價隱含 FY2027–FY2032 統一營業利益率", f"=(B{4}-B{4 + 3})/B{4 + 1}+sbc_r", "0.0%")
rv("m0", "模型情境 B FY2027–FY2032 營收加權營業利益率", "=(" + "+".join(f"PL!{ref('B', 'oi', y)}" for y in range(2027, 2033)) + ")/(" + "+".join(f"PL!{ref('B', 'rev', y)}" for y in range(2027, 2033)) + ")", "0.0%")
rv("gapm", "現價隱含 − 模型（百分點）", f"=(B{4 + 4}-B{4 + 5})*100", "0.0")
rv("mdc", "現價隱含 EV/EBIT（現價 EV ÷ FY2027E 營業利益，情境 B）", f"=(px*sh_dil/1000-cash_0-inv_v+fin_lease+debt_0+mi_0)/PL!{ref('B', 'oi', 2027)}", "0.00", f"分子分母不同期間時序（市值 {PXDS}、營業利益 FY2027E）")
rv("sum", "摘要（公式組字）", f'="現價 "&TEXT(px,"#,##0")&" 日圓隱含 FY2027–FY2032 營業利益率約 "&TEXT(B{4 + 4},"0.0%")&"，模型情境 B 為 "&TEXT(B{4 + 5},"0.0%")&"（"&IF(B{4 + 4}>B{4 + 5},"現價要求高於模型","現價要求低於模型")&" "&TEXT(ABS(B{4 + 6}),"0.0")&" 個百分點）；FY2026 公司指引營業利益 135.2–142.9 十億日圓（營收 519.4–530.6，利益率約 26–27%，Interested-party，不進模型）。"', "@")
# ================= Recon =================
RC["A1"] = "Recon — 對帳：公司指引、9M 實績、共識（Q3 決算前）、地區與單位經濟。比較字樣由公式依數值組字。"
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
rch("1. 合併層：模型 FY2026E vs 公司指引（Interested-party，2026-11-10 首次提供全年區間，取中點）、9M 實績與共識", ["項目", "模型情境 B", "對照值", "差", "說明"])
rc("r26", "FY2026E 營收（¥B）vs 公司指引中點 525.0（519.4–530.6）", f"={BPL('rev', 2026)}", fv("g.fy.rev") / 1000, "=B{r}/C{r}-1", "v0.2 起第四季取公司指引中點（Interested-party）", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("o26", "FY2026E 營業利益（¥B）vs 公司指引中點 139.1（135.2–142.9）", f"={BPL('oi', 2026)}", fv("g.fy.oi") / 1000, "=B{r}/C{r}-1", "9M 實績 131.2；模型 Q4 營業利益見下方", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("m26", "FY2026E 營業利益率 vs 公司指引中點", f"={BPL('oi', 2026)}/{BPL('rev', 2026)}", fv("g.fy.oi") / fv("g.fy.rev"), "=(B{r}-C{r})*100", "差為百分點", fmts=[None, "0.0%", "0.0%", "0.0"])
rc("n26", "FY2026E 歸屬淨利（¥B）vs 公司指引中點 132.6（129.7–135.6）", f"={BPL('ni', 2026)}", fv("g.fy.ni") / 1000, "=B{r}/C{r}-1", "9M 實績 125.0（含匯兌與金融資產評價利益）", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("q4r", "FY2026E 隱含 Q4 營收（¥B；模型全年減 9M 實績 411.693）", f"={BPL('rev', 2026)}-q9_rev/1000", fv("g.q4.rev") / 1000, "=B{r}/C{r}-1", "對照＝公司 Q4 指引中點 113.3（107.7–118.9；Interested-party；模型第四季取各地區指引中點）", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("q4o", "FY2026E 隱含 Q4 營業利益（¥B；模型全年減 9M 實績 131.235）", f"={BPL('oi', 2026)}-q9_oi/1000", "=gq4_oi", "=B{r}-C{r}", "對照＝公司 Q4 指引中點 7.9（4.0–11.7）；差為十億日圓；2025Q4 實績 7.2", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("q4m", "FY2026E 隱含 Q4 營業利益率", "=B{p}/B{q}", "=C{p}/C{q}", "=(B{r}-C{r})*100", "差為百分點；2025Q4 實績 5.8%", fmts=[None, "0.0%", "0.0%", "0.0"])
rc("c26", "FY2026E 營收 vs 賣方共識 511.91（2026-10-06，Q3 決算前，只作歷史對照）", f"={BPL('rev', 2026)}", fv("cons.rev26"), "=B{r}/C{r}-1", "S&P Global 經 stockanalysis；範圍 490.1–537.0", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("e26", "FY2026E EPS（日圓）vs 賣方共識 141.75（2026-10-06，Q3 決算前）", f"={BPL('eps', 2026)}", fv("cons.eps26"), "=B{r}/C{r}-1", "9M EPS 實績 158.85（含匯兌利益與 2026Q1 起的金融資產評價）；共識在 9M 決算前", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
for k in ("r26", "o26", "m26", "n26", "q4r", "q4o", "q4m", "c26", "e26"):
    rr = RCR[k]
    for c in range(1, 5):
        v = RC.cell(rr, c).value
        if isinstance(v, str): RC.cell(rr, c).value = v.replace("{r}", str(rr)).replace("{p}", str(RCR["q4o"])).replace("{q}", str(RCR["q4r"]))
rch("2. 地區（依客戶所在地，公司決算說明資料口徑）：9M 2026 實績 vs 模型 FY2026E 隱含 Q4", ["地區", "9M 2026 實績（¥B）", "9M 年增（對 9M 2025）", "模型 FY2026E", "隱含 Q4（¥B）", "2025Q4 實績（¥B）", "隱含 Q4 年增", "實績 FY2025（¥B）"])
for k, z in R5:
    rr = rc("h1" + k, z, f"=q9_{k}/1000", f"=q9_{k}/q9p_{k}-1", f"=PL!{ref('B', 'r_' + k, 2026)}", None, f"=q4p_{k}/1000", None, f"={HC('r_' + k, 2025)}", fmts=[None, "#,##0.0", "0.0%", "#,##0.0", "#,##0.0", "#,##0.0", "0.0%", "#,##0.0"])
    RC.cell(rr, 5, f"=D{rr}-B{rr}").number_format = "#,##0.0"; RC.cell(rr, 7, f"=E{rr}/F{rr}-1").number_format = "0.0%"
rc("h1t", "合計", f"=SUM(B{RCR['h1kr']}:B{RCR['h1ot']})", f"=B{RCR['h1t'] if 'h1t' in RCR else 0}", f"=SUM(D{RCR['h1kr']}:D{RCR['h1ot']})", f"=SUM(E{RCR['h1kr']}:E{RCR['h1ot']})", f"=SUM(F{RCR['h1kr']}:F{RCR['h1ot']})", None, f"=SUM(H{RCR['h1kr']}:H{RCR['h1ot']})", fmts=[None, "#,##0.0", "0.0%", "#,##0.0", "#,##0.0", "#,##0.0", "0.0%", "#,##0.0"])
RC.cell(RCR["h1t"], 3, "=q9_rev/q9p_rev-1").number_format = "0.0%"; RC.cell(RCR["h1t"], 7, f"=E{RCR['h1t']}/F{RCR['h1t']}-1").number_format = "0.0%"
rc("h1x", "說明：公司 Q4 地區指引（Interested-party，模型取中點）：韓國 69.3–75.3、中國 9.2–11.3、日本 3.1–3.9、北美及歐洲 12.9–14.1、其他 13.2–14.3（¥B）", None)
rch("3. 命題單位經濟（FY2025A、FY2026E、FY2030E；情境 A／B／C）", ["項目", "情境 A", "情境 B", "情境 C", "說明"])
rc("uev25", "FY2025A 營收（¥B）", f"=PL!{ref('B', 'rev', 2025)}", None, None, "Hist 頁實績", fmts=[None, "#,##0.0"])
rc("urv26", "FY2026E 營收（¥B）", *["=PL!" + ref(s, "rev", 2026) for s in "ABC"], "三情境同值：AI 效應自 FY2027 起", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("urv30", "FY2030E 營收（¥B）", *["=PL!" + ref(s, "rev", 2030) for s in "ABC"], "量的路徑收斂至 gL；C 情境另扣注意力分流與 ARPPU 侵蝕", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("ufc30", "FY2030E 價格因子（定價權×侵蝕×AI 增量；不含匯率；匯率係數見 PL 頁 fxk／fxu／fxc 列）", *["=PL!" + ref(s, "fct", 2030) for s in "ABC"], "匯率另列（FY2027 起一次性，韓元 krw÷FY2026 平均）", fmts=[None, "0.000", "0.000", "0.000"])
rc("upr30", "FY2030E 人事＋研發成本（¥B；員工數 × 每人成本 × AI 節省）", *["=PL!" + ref(s, "pers", 2030) for s in "ABC"], "FY2025A 154.5、FY2026E 見 PL", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("usav30", "FY2030E AI 人力成本節省（增量，¥B）", *["=PL!" + ref(s, "sav", 2030) for s in "ABC"], "", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("uup30", "FY2030E AI 營收增量（¥B）", *["=PL!" + ref(s, "upl", 2030) for s in "ABC"], "", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("uero30", "FY2030E ARPPU 侵蝕＋注意力分流損失營收（¥B）", *["=PL!" + ref(s, "ero", 2030) + "+PL!" + ref(s, "att", 2030) for s in "ABC"], "侵蝕", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("uinf30", "FY2030E 推論成本（¥B）", *["=PL!" + ref(s, "inf", 2030) for s in "ABC"], "全體員工使用；占營收約 0.01%，不重大", fmts=[None, "#,##0.0000", "#,##0.0000", "#,##0.0000"])
rc("uain30", "FY2030E AI 淨效果（營業利益，¥B）", *["=PL!" + ref(s, "ain", 2030) for s in "ABC"], "三情境分化：A＝節省與增量大、侵蝕小；C 相反（模型輸出，非獨立證據）", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("uinfr", "FY2030E 推論成本占營收", *["=PL!" + ref(s, "inf", 2030) + "/PL!" + ref(s, "rev", 2030) for s in "ABC"], "推論成本占營收", fmts=[None, "0.0000%", "0.0000%", "0.0000%"])
def _el(c):
    sc = "ABC"[c]
    rv, pe = f"PL!{ref(sc, 'rev', 2027)}", f"PL!{ref(sc, 'pers', 2027)}"
    d_rev = f"({rv}-PL!{ref(sc, 'r_jp', 2027)})"
    d_var = f"{d_rev}*(roy_r+pay_r+adv_r+oc_r+osg_r)"
    d_per = f"{pe}*fcs*(krw/krw_c)/PL!{ref(sc, 'fxc', 2027)}*1"
    return f"=({d_rev}-{d_var}-{d_per})/{d_rev}"
rc("uelas", "匯率彈性（FY2027E）：模型營業利益變動 ÷ 營收變動（所有外幣同步變動 1%；解析式：外幣營收×(1−成本率合計)−外幣人事成本，÷外幣營收）", *[_el(c) for c in range(3)], "由 Recon 公式直接算；整本重算驗證（fx 與 krw 同降約 13%）約 27%，見 README", fmts=[None, "0.0%", "0.0%", "0.0%"])
rc("uelac", "對照：公司自揭匯率敏感度（營業利益變動 ÷ 營收變動，約 10%；Interested-party，只作對照，不反推參數）", None, 0.10, None, "差距原因：權利金、支付手續費、廣告宣傳費與其他成本率在模型內為營收固定比率（自然避險）；人事＋研發只有外幣成本占比 fcs 部分隨匯率；公司的外幣成本結構（各地區員工與外包）未取得", fmts=[None, None, "0.0%"])
rc("ucph", "FY2025A 每人人事＋研發成本（百萬日圓）／FY2030E 情境 B、C", f"=PL!{ref('B', 'cph', 2025)}", "=PL!" + ref("B", "cph", 2030), "=PL!" + ref("C", "cph", 2030), "A 欄為 FY2025A 實績（期末員工數口徑）；B、C 欄為 FY2030E 扣 AI 節省前", fmts=[None, "0.00", "0.00", "0.00"])
rcur[0] += 1
RC.cell(rcur[0], 1, "4. 反解（整本重算）：見 Sens 頁下方「反解」區（建置時由敏感度重算寫入）"); RCR["kreq_hint"] = rcur[0]
rcur[0] += 2
rch("5. DCF（股票薪酬加回）對照：只作對照，不進加權目標價", ["項目", "情境 A", "情境 B", "情境 C", "情境加權", "說明"])
rc("sb0", "DCF 每股價值（評價日；現行）", *[f"=Val!{c}{VR['ps0']}" for c in "BCD"], None, "現行 DCF，sbc_r＝0（IFRS 營業利益已含股票薪酬）", fmts=[None, "#,##0", "#,##0", "#,##0"])
rc("sb1", "DCF 每股價值（評價日；股票薪酬加回）", *[f"=Val!{c}{VR['ps0s']}" for c in "BCD"], None, "加回現值見 Val 頁；sbc_ab 為實測近似（FY2025 權益交割型）", fmts=[None, "#,##0", "#,##0", "#,##0"])
rc("sb2", "DCF 目標價（現行）", *[f"=Val!{c}{VR['dcf']}" for c in "BCD"], f"=Val!B{VR['tpdcf']}", "", fmts=[None, "#,##0", "#,##0", "#,##0", "#,##0"])
rc("sb3", "DCF 目標價（股票薪酬加回）", *[f"=Val!{c}{VR['dcfs']}" for c in "BCD"], f"=Val!B{VR['tpdcfs']}", "對照；不進加權目標價", fmts=[None, "#,##0", "#,##0", "#,##0", "#,##0"])
rc("sb4", "加回幅度區間（sbc_ab 低／基準／高：DCF 目標價加回的增加額，線性按 sbc_ab 比例；日圓）", f"=(Val!C{VR['dcfs']}-Val!C{VR['dcf']})*In!D{INR['sbc_ab']}/sbc_ab", f"=Val!C{VR['dcfs']}-Val!C{VR['dcf']}", f"=(Val!C{VR['dcfs']}-Val!C{VR['dcf']})*In!F{INR['sbc_ab']}/sbc_ab", None, "欄 B／C／D＝sbc_ab 低（FY2024 0.72%）／基準（FY2025 0.93%）／高（FY2025 合計 1.21%）；情境 B", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("sbs", "摘要（公式組字）", f'="DCF 目標價（股票薪酬加回）"&TEXT(Val!B{VR["tpdcfs"]},"#,##0")&" 日圓，較現行 DCF "&TEXT(Val!B{VR["tpdcf"]},"#,##0")&" 日圓多 "&TEXT(Val!B{VR["sbcd"]},"#,##0.0")&" 日圓；加回以占營收 "&TEXT(sbc_ab,"0.00%")&"（FY2025 實測）計；明確期最後一年股票薪酬占營收假設維持此比率，遠低於 G13 門檻 15%；只作對照，不進加權目標價。"')
RC.column_dimensions["A"].width = 70
for c in "BCDEFGH": RC.column_dimensions[c].width = 16
# ================= Sens =================
SENS = json.load(open(A.sens, encoding="utf-8")) if A.sens and os.path.exists(A.sens) else {}
cases = []
SKIP = ("cons_tp", "tp_wA", "tp_wB", "tp_wC", "sbc_ab", "sbc_r", "shr_pol")
for row_ in ROWS:
    if row_[0] == "sec": continue
    key, item, unit, lo, base, hi = row_[:6]
    if key in SKIP or key.endswith(("_A", "_B", "_C")): continue
    for side, v in (("低", lo), ("高", hi)):
        if isinstance(v, (int, float)) and isinstance(row_[4], (int, float, str)) and v != (base if isinstance(base, (int, float)) else None):
            cases.append((key, side, [(key, v)], item))
AIOFF = [(f"{k}_{L}", 0.0) for k in ("ai_dev", "ai_up", "aier", "ai_att") for L in "ABC"] + [("tpd", 0.0)]
EXTRA = [("combo_route", "低", [("ptok", blend("Luna")), ("tok_mult", tm[3])], "聯動：改走便宜模型（token 市價取低、每任務 token 取高）"),
         ("combo_pxcost", "高", [("ptok", blend("Sol")), ("tpd", 6000.0)], "聯動：token 市價高且用量高（價格與用量同向；推論成本仍不重大）"),
         ("peer_ps_db", "低", [("ps_med", PPG["db_last_quarter"]["median"])], "同業 P/S＝資料庫最近一季中位（對照，G7 第 2 條）"),
         ("rel_ps_only", "高", [("cm_adj", RM["ps_reading"])], "相對倍數只用 PS 讀數（ps_only）"),
         ("rel_psg_only", "低", [("cm_adj", RM["psg_reading"])], "相對倍數只用 PSG 讀數（psg_only）"),
         ("rel_one", "低", [("cm_adj", 1.0)], "相對倍數＝1.00（不調整同業中位；診斷案，不作基準）"),
         ("beta_peer_ref", "低", [("beta", round(0.67 * 0.33 + 0.33, 4))], "β 對照：同業中位 0.33 做 Blume 調整（0.551；同業中位不是本公司 β 來源，只作對照）"),
         ("tv_alt", "高", [("tv_alt", 1.0)], "終值改用 FCFF×(1+g) 的替代法（DCF 規格第 4 節）"),
         ("no_opt", "低", [("opt_n", 0.0)], "不計選擇權稀釋（opt_n＝0）"),
         ("combo_ai_off", "低", AIOFF, "AI 全關：無 AI 節省、無營收增量、無侵蝕與注意力分流、無推論成本（對照）"),
         ("combo_9m_rates", "低", [("roy_r", rat9(["c_roy"], Q9)), ("pay_r", rat9(["s_pay"], Q9)), ("adv_r", rat9(["s_adv"], Q9)), ("oc_r", rat9(["c_oth"], Q9)), ("osg_r", rat9(["s_dep", "s_oth"], Q9))], "成本率全取 2026 年前三季（9M）實績比率（對照；只動 FY2027 起，漏掉第四季季節性）"),
         ("combo_ttm_rates", "低", [(k_, ratq(ks_, QS[3:])) for k_, _, ks_ in RATS], "成本率全取最近四季（2025Q4–2026Q3）比率（v0.1 的做法；只動 FY2027 起）"),
         ("combo_cost_flat", "高", [("w", 0.06), ("gh", 0.04)], "聯動：員工年增與每人成本年增同取高（成本通膨且人力擴張；AI 節省不變）")]
cases += EXTRA
SE["A1"] = "Sens — 敏感度：一次改一個 In 頁輸入（敏感度低／高，整本以 LibreOffice 重算），讀加權目標價。token 市價高案只動成本一邊，標「上界」；聯動案另列。"
SE["A2"] = "豁免：cons_tp 不列：只作對照，不進模型；ai_dev_A 等情境專屬列不列：已由情境 A／B／C 加權涵蓋；sbc_ab、sbc_r 不列：只用於 Val 對照列或為 0（IFRS 已扣）；shr_pol 不列：政策下限只在股利取孰高，不影響目標價。"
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
SE.cell(rr, 1, "反解（整本重算；支持現價所需值與評等翻轉值；建置時由 sens_nexon.py 寫入）").font = BOLD; SE_K0 = rr; rr += 1
hdr(SE, rr, ["變數", "支持現價（目標價＝現價）所需值", "基準值", "評等升一級邊界（上檔空間 +25%，目標價＝1.25×現價）所需值", "評等降一級邊界（上檔空間 −25%，目標價＝0.75×現價）所需值"]); rr += 1
KR = SENS.get("kreq", {})
SE_KR = {}
for kk, lab in (("g27_kr", "FY2027 韓國量的年增"), ("pi", "ARPPU 定價權：年變動（FY2027 起）"), ("fx", "日圓兌美元（FY2027 起）")):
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
rd("a1", f'"Nexon（3659）個股模型 {VER}｜build_id {BUILD_ID}｜資料截止日 "&TEXT(data_date,"yyyy-mm-dd")&"｜成品日 {VDATE}｜股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"｜目標時點 "&TEXT(tp_date,"yyyy-mm-dd")&"｜本版未做先驗"')
rd("sp", '""')
rd("thesis", '"命題：AI 進入遊戲開發與營運後，Nexon（長營運 IP、免費遊玩加道具內購）的價值取決於（1）人力成本節省與營運加速（AI 工具降低人事與研發成本、加速內容更新）與（2）長營運 IP 的付費使用者經濟（付費人數 × ARPPU 的定價權）能否蓋過 AI 生成內容增加供給造成的 ARPPU 與注意力侵蝕；公司稱創意決策以人為中心、同時加速 AI 活用，未揭露 AI 營收、成本或人數變化；AI 推論成本在全體員工使用下仍不重大。"')
rd("rec", f'"投資建議："&{VB("rec")}&"（估值評等 "&{VB("vrate")}&"；收支合計 "&{T(VB("gate"), "#,##0.0")}&" 十億日圓，"&{VB("gatej")}&"）。條件式：在韓國與全球 MapleStory 增長於 FY2027 後逐年收斂、中國與北美及歐洲營收回落、ARPPU 無趨勢、成本率守住 FY2026 全年水準的前提下成立；ARC Raiders 一次性高基期消退快於假設、或 ARPPU 持續下滑即失效。"')
for i, t in enumerate(("營收＝依客戶所在地五個地區（韓國、中國、日本、北美及歐洲、其他）；各地區＝量的路徑（FY2027 年增向長期成長收斂）× ARPPU 定價權 × AI 營收增量 ×（1−ARPPU 侵蝕）× 匯率傳導（自建命題，待 unit_economics 擴充）。",
                       "成本＝員工數 × 每人人事與研發成本 ×（1−AI 節省）＋權利金率、支付手續費率、廣告宣傳費率與其他成本率（FY2026 全年，持平）× 營收；AI 淨效果＝人力成本節省＋營收增量−侵蝕與分流損失−推論成本，三情境分化。",
                       "地區為公司決算說明資料與有價證券報告書的『依客戶所在地』口徑；IFRS 8 報告分部（依子公司所在地：日本、韓國、中國、北美、其他含歐洲）口徑不同（FY2025 韓國分部 400.7 對客戶所在地 250.0），合計皆等於合併營收，見 README。",
                       "價值由 DCF 與 Comparable 各半，並看收支關卡；Comparable 用同業 P/S 中位 × 歷史相對倍數；評價日股權價值已扣已宣告的特別股利 415 日圓（約 3,240 億日圓（說明資料圖示 324.2 十億日圓），2026-11-25 支付，現價為除息後）。"), 1):
    rd(f"p{i}", f'"{t}"')
rd("ans1", f'"Q：長營運 IP 的付費使用者經濟能撐住成長嗎？答：模型情境 B 下營收 FY2025A "&{T(PBR("rev", 2025), "0.0")}&" → FY2026E "&{T(PBR("rev", 2026), "0.0")}&" → FY2030E "&{T(PBR("rev", 2030), "0.0")}&" 十億日圓；FY2030E 價格因子 "&{T(PBR("fct", 2030), "0.000")}&"（ARPPU 無趨勢基準，不含匯率），韓元傳導係數 "&TEXT(PL!{ref('B','fxk',2030)},"0.000")&"；韓國 FY2030E "&{T(PBR("r_kr", 2030), "#,##0.0")}&" 十億日圓。模型輸出，非獨立證據。"')
rd("ans2", f'"Q：AI 淨效果多大？答：FY2030E 情境 A／B／C 的 AI 淨效果（營業利益）為 "&{T("PL!"+ref("A","ain",2030), "#,##0.0")}&"／"&{T("PL!"+ref("B","ain",2030), "#,##0.0")}&"／"&{T("PL!"+ref("C","ain",2030), "#,##0.0")}&" 十億日圓；推論成本僅 "&{T("PL!"+ref("B","inf",2030), "0.000")}&" 十億日圓（占營收 "&{T("PL!"+ref("B","inf",2030)+"/PL!"+ref("B","rev",2030), "0.000%")}&"），不重大。"')
rd("ans3", f'"Q：現價要求什麼？答："&RevDCF!B{RVR["sum"]}')
rd("o1", f'"1. 營收：FY2026E "&{T(PBR("rev", 2026), "#,##0.0")}&" 十億日圓（9M 實績 411.7；公司全年指引 519.4–530.6），FY2027E "&{T(PBR("rev", 2027), "#,##0.0")}&"，FY2030E "&{T(PBR("rev", 2030), "#,##0.0")}&"（以上為情境 B 模型輸出）。"')
rd("o2", f'"2. 利益率：FY2026E 營業利益 "&{T(PBR("oi", 2026), "#,##0.0")}&" 十億日圓（9M 實績 131.2；指引 135.2–142.9），營業利益率 "&{T(PBR("oi", 2026)+"/"+PBR("rev", 2026), "0.0%")}&"；FY2027E "&{T(PBR("oi", 2027)+"/"+PBR("rev", 2027), "0.0%")}&"，FY2030E "&{T(PBR("oi", 2030)+"/"+PBR("rev", 2030), "0.0%")}&"。"')
rd("o3", f'"3. 估值：DCF "&{T(VB("tpdcf"))}&"、Comparable "&{T(VB("tpcomp"))}&"、加權 "&{T(VB("tp"))}&" 日圓；現價 "&{T(VB("px"))}&"（"&TEXT(px_date,"yyyy-mm-dd")&"，除特別股利後）；DCF 與 Comparable 落差 "&{T(VB("gap"))}&" 日圓，時點與倍數可完全分解。"')
rd("o4", f'"4. 收支：FY2027–FY2031 自由現金流扣股利合計 "&{T(VB("gate"), "#,##0.0")}&" 十億日圓，關卡"&{VB("gatej")}&"；無借款，評價日現金與其他存款 "&{T("cash_0", "#,##0")}&" 十億日圓（含待付特別股利 "&{T("div_pay", "#,##0")}&"）。"')
rd("o5", f'"5. 成本側：人事＋研發成本 FY2025A "&{T(PBR("pers", 2025), "#,##0.0")}&" → FY2030E "&{T(PBR("pers", 2030), "#,##0.0")}&" 十億日圓（情境 B）；員工數 FY2025 末 9,834、2026-09-30 9,894；開發人員數未揭露。AI 節省幅度為 Assumed。"')
rd("hero", f'"加權目標價 "&{T(VB("tp"))}&" 日圓，上檔空間 "&{T(VB("up"), "+0.0%;-0.0%")}&"（現價 "&{T(VB("px"))}&"，"&TEXT(px_date,"yyyy-mm-dd")&" 收盤）；DCF "&{T(VB("tpdcf"))}&"、Comparable "&{T(VB("tpcomp"))}&"。2026 年前三季營收 +17%、營業利益 +12%，含 ARC Raiders 高基期與有利匯率；第四季取公司指引，結論依賴 MapleStory 延續與相對倍數 "&TEXT(cm_adj,"0.00")&"（現行 "&TEXT(ps_cp/ps_med,"0.00")&"）。"')
rd("diag", f'"發布前合理性診斷（G3）：DCF 目標價 ÷ 現價 "&{T(VB("tpdcf")+"/"+VB("px"), "0.00")}&" 倍（"&IF(AND({VB("tpdcf")}/{VB("px")}>=0.25,{VB("tpdcf")}/{VB("px")}<=4),"在 0.25–4 倍內","超出 0.25–4 倍，須診斷")&"）；EV "&IF(Val!C{VR["ev"]}>0,"為正","為負")&"；評等 "&{VB("vrate")}&IF(OR({VB("vrate")}="強力買進",{VB("vrate")}="強力放空"),"，須診斷","，非強力評等")&"；FY2026E 營收較公司指引中點 "&TEXT({PBR("rev", 2026)}/{fv("g.fy.rev") / 1000}-1,"+0.0%;-0.0%")&"、營業利益較指引中點 "&TEXT({PBR("oi", 2026)}/{fv("g.fy.oi") / 1000}-1,"+0.0%;-0.0%")&"（門檻 10%："&IF(OR(ABS({PBR("rev", 2026)}/{fv("g.fy.rev") / 1000}-1)>0.1,ABS({PBR("oi", 2026)}/{fv("g.fy.oi") / 1000}-1)>0.1),"超出，須診斷","未超出")&"）。診斷結論：Comparable（P/S 主腿）"&{T(VB("tpcomp"))}&" 日圓，DCF "&{T(VB("tpdcf"))}&" 日圓，落差 "&{T(VB("gap"))}&" 日圓；Comparable P/S "&{T(VB("pm"), "0.00")}&" 倍（同業中位 "&TEXT(ps_med,"0.00")&" × rel_mult "&TEXT(cm_adj,"0.00")&"）、DCF 隱含 P/S "&{T(VB("mdcf"), "0.00")}&" 倍，WACC "&TEXT({VB("wacc")},"0.0%")&"（日圓名目 rf "&TEXT(rf,"0.00%")&" 加低 Beta "&TEXT(beta,"0.00")&"）；落差分解（情境 B，每股日圓）：相對倍數重估 "&{T(VB("gap_rr"))}&"（本公司現行 P/S "&TEXT(ps_cp,"0.00")&" 只有同業中位的 "&TEXT(ps_cp/ps_med,"0.00")&" 倍，Comparable 取歷史相對水準 rel_mult，不是現行相對倍數）、淨現金 "&{T(VB("gap_nc"))}&"、時點與股利 "&{T(VB("gap_t"))}&"；DCF 偏低的來源是情境 B 營業利益率由 FY2026E "&{T(PBR("oi", 2026)+"/"+PBR("rev", 2026), "0.0%")}&" 降至 FY2032E "&{T(PBR("oi", 2032)+"/"+PBR("rev", 2032), "0.0%")}&"（每人成本年增高於營收年增，AI 節省只有每年 1.5%，Assumed），是假設與區間問題，不是建模錯誤。"')
rd("dist", f'IF({VB("dist")}<5,"評等距最近邊界僅 "&{T(VB("dist"), "0.0")}&" 個百分點（加權目標價再 "&TEXT(IF({VB("up")}<0,0.75*{VB("px")},1.25*{VB("px")})-{VB("tp")},"+#,##0;-#,##0")&" 日圓即翻轉評等）。{COND}","評等距最近邊界 "&{T(VB("dist"), "0.0")}&" 個百分點。")')
rd("drv", f'"驅動：各地區營收＝量的路徑 × 價格因子 × 匯率係數（韓國乘韓元係數，中國、北美及歐洲、其他乘美元係數，日本不乘）；人事＋研發成本另乘外幣成本係數；量的年增＝長期成長＋(FY2027 年增−長期成長)×收斂係數^(年數−1)−AI 注意力分流；價格因子＝(1+定價權)^年數×(1−ARPPU 侵蝕)^年數×(1+AI 營收增量)^年數。地區合計＝合併營收（核對列歷史差為 0）。成本＝員工數×每人成本×AI 節省＋權利金、支付手續費、廣告宣傳費與其他成本率×營收（FY2026 全年，持平）；FY2026E＝9M 實績＋Q4 估（Q4 營收取公司各地區指引中點；Q4 變動成本由營業利益指引反推，人事＋研發取 2025Q4 水準×員工數比）；Q4 FCFF 的營運資金增加＝nwc_k×(2026Q4 營收−2025Q4 營收)。"')
rd("ver", f'"{VER}（{VDATE}，全市場稽核修正）：第四季營收與營業利益改取公司 2026-11-10 指引中點；FY2027 起的成本率由最近四季改為 FY2026 全年；期間內股利 45 → 60 日圓；Comparable 改除以基本股數、不再扣非控制權益；更正 MapleStory 與三大 IP 的年增率寫法。v0.1（2026-12-07，第三批新建）：評價日 2026-09-30（2026 年第 3 季資產負債表，2026-11-10 公布）；現價 {PXDS} 收盤 "&TEXT(px,"#,##0")&" 日圓（讀 data/tools/px.py）、rf 日本 10 年期 "&TEXT(rf,"0.000%")&"、同業 P/S 讀 peer_ps_{PX.DATE}_nexon.json（七家皆 {PXDS} 價格日，中位 "&TEXT(ps_med,"0.00")&"）、相對倍數方法 v2（geo_base "&TEXT(cm_adj,"0.00")&"）；終值折現年數已量測：公式年數＝評價日到 FY2032 年底，不修改；股票薪酬占營收實測 0.93%，G13 不適用；淨現金橋與股數依 DCF 規格 v1.1.4 第 3a 節（特別股利已宣告未付、選擇權庫藏股法、其他存款計入、租賃全額、非營業投資帳面）。本版未做先驗；未做 Meta 的算力、自用 AI 讀法 2、Wattonomics、三層協調（不適用：非算力公司、非 Siliconomics 覆蓋）。"')
rd("rm1", f'"相對倍數與 Comparable 口徑（G6）：rel_mult＝"&TEXT(cm_adj,"0.00")&"（PS 與 PSG 兩讀數幾何平均，來源 relmult_hist/out/nexon.json，Derived）。Comparable 主腿：同業 P/S 中位 "&TEXT(ps_med,"0.00")&"（七家，"&TEXT(px_date,"yyyy-mm-dd")&" 價格日；對照案資料庫季末中位 "&TEXT(ps_db,"0.00")&"）× rel_mult "&TEXT(cm_adj,"0.00")&" ＝ "&TEXT({VB("pm")},"0.00")&" 倍，乘目標時點 TTM 營收（相鄰會計年度依日數加權）後 ÷ 評價日基本流通股數。本公司現行 P/S "&TEXT(ps_cp,"0.00")&"（共用檔口徑），為同業中位的 "&TEXT(ps_cp/ps_med,"0.00")&" 倍。Sens 另列同業 P/S＝資料庫最近一季中位案、ps_only "&TEXT(rm_ps,"0.00")&"、psg_only "&TEXT(rm_psg,"0.00")&"、rel_mult＝1.00、20 季最低與最高。用本公司現行相對值時加權目標價 "&TEXT(Val!B{VR["alt_cur"]},"#,##0")&" 日圓（"&Val!D{VR["alt_cur"]}&"）、只用 PS 讀數 "&TEXT(Val!B{VR["alt_ps"]},"#,##0")&" 日圓（"&Val!D{VR["alt_ps"]}&"）。盈餘型倍數（P/E、EV/EBIT）同業資料未取得，未作對照列。"')
rd("rm2", f'IF(rm_div>0.3,"PS 與 PSG 兩讀數差異大（分歧度 "&TEXT(rm_div,"0%")&"，超過 30%）：PS 讀數 "&TEXT(rm_ps,"0.00")&"、PSG 讀數 "&TEXT(rm_psg,"0.00")&"。成長比：本公司 TTM 營收年增 "&TEXT(rm_gco,"0.0%")&"，同業中位 "&TEXT(rm_gpe,"0.0%")&"（方法 v2，{RM["growth_ratio"]["quarter"]}，{RM["growth_ratio"]["n_peers"]} 家同業有值、門檻 {RM["growth_ratio"]["threshold"]}），成長比 "&TEXT(rm_gr,"0.00")&"。","PS 與 PSG 兩讀數分歧度 "&TEXT(rm_div,"0%")&"（PS 讀數 "&TEXT(rm_ps,"0.00")&"、PSG 讀數 "&TEXT(rm_psg,"0.00")&"），未超過 30%，兩讀數落在同一評等區間內；成長比 "&TEXT(rm_gr,"0.00")&"（本公司 TTM 營收年增 "&TEXT(rm_gco,"0.0%")&"、同業中位 "&TEXT(rm_gpe,"0.0%")&"，{RM["growth_ratio"]["quarter"]}）。")')
rd("sp2", '""')
rd("h_md", '"市場資料日期"', formula=True)
rd("md1", f'"現價 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤，經 px.py）；rf {PXR["date"]}；同業 P/S：七家皆 {PXDS}（逾期 {PPG["n_stale"]} 家），TTM 營收季末多為 2026-06-30 或 2026-09-30（Konami 的 TTM 疑偏高，Nexon 自身股數為共用檔舊值，見 README 限制）；匯率採現價日即期（FY2026 Q4 與 FY2027 起）與 Q1–Q3 公司適用匯率平均；共識目標價 2026-10-06（Q3 決算前）。"')
rd("h_fail", '"主要失效條件"', formula=True)
rd("f1", '"MapleStory 韓國與全球營收增長中斷（觀察：公司每季揭露的 MapleStory 年增率；2026 年第 3 季 MapleStory 系列 +72%、Dungeon&Fighter −33%，三大 IP 合計 +24%，全公司營收 +16.6%；Q4 公司預期 MapleStory 約 +70%，Interested-party）。"')
rd("f2", '"ARC Raiders 與其他新作營收回落快於假設（觀察：北美及歐洲地區營收：2026Q1 44.5→Q2 25.5→Q3 13.3 十億日圓；FY2027 基準 −10%）。"')
rd("f3", '"AI 沒有帶來人事與研發成本率下降，或 ARPPU 持續下滑（觀察：每名員工人事＋研發成本 FY2025 15.7→TTM 16.1 百萬日圓；公司 ARPPU 與付費率逐季）。"')
rd("h_risk", '"風險登錄"', formula=True)
RISK_HDR = rrd[0]
for t in (("風險", "是否建模", "理由", "觀察指標"),
          ("MapleStory 與 Dungeon&Fighter 的 IP 週期（單一 IP 集中；三大 IP 占營收約 70%）", "是（各地區量的年增區間）", "公司只揭露各 IP 年增率與三大 IP 合計，單一 IP 絕對營收未揭露，分不出來", "公司每季 IP 年增率"),
          ("匯率（韓元、人民幣、美元兌日圓；非日圓營收約 97%）", "是（Sens：fx、fx_26）", "營收以日圓報、海外收入以外幣計；Q3 對去年同期韓元 +5.5%、人民幣 +14.1%、美元 +8.0%", "公司適用匯率與 Q4 敏感度"),
          ("生成式 AI 供給與 UGC 競爭（MapleStory Worlds 等）", "是（ARPPU 侵蝕、注意力分流）", "公司稱以人為中心並加速 AI 活用；外部供給增加無證據", "公司 ARPPU、付費率與 MAU"),
          ("中國授權夥伴與政策（Dungeon&Fighter 中國、MapleStory 中國）", "是（中國年增區間）", "中國營收季度波動大（2025 各季 16.7–37.6）；營運由夥伴負責，政策風險未建模", "中國地區季度營收"),
          ("資本配置（特別股利已付；一年期買回計畫 2026-01 完成；新計畫未公告）", "是（bb 區間、dps_reg）", "規格第 3a 節：計畫完成後不外推；政策為前一年度營業利益 33% 以上", "公司適時開示")):
    r_ = rrd[0]; rrd[0] += 1
    for c, v in enumerate(t, 1): RD.cell(r_, c, v)
rd("sp3", '""')
rd("h_load", '"承重最大的 Assumed／Analogy 與可證偽指標"', formula=True)
rd("l1", '"各地區 FY2027 量的年增（g27，韓國基準 3%、區間 −8%～+10%；北美及歐洲基準 −10%、區間 −30%～+10%）與長期成長 gL（基準 3%、區間 1–4%）：可證偽：公司每季地區營收與 IP 年增率。"')
rd("l2", '"ARPPU 定價權 pi（基準 0%，區間 −4%～+3%）：公司 ARPPU（定義與標題範圍未揭露、水準與營收分項對不起來）2025Q3→2026Q3 +33%；量與價分不出來，只能以公司揭露的 ARPPU 與付費率方向作證偽指標。"')
_psonly = next(r_ for k_, sd_, r_, _ in SE_ROWS if k_ == "rel_ps_only")
rd("l3", f'"相對倍數 rel_mult（cm_adj，基準 geo_base，區間 20 季最低到最高）：主腿為 P/S 口徑；可證偽：本公司現行 P/S 相對值（Val 頁 rel）持續高於或低於 rel_mult。rel_mult 只用 PS 讀數時加權目標價（Sens）約 "&TEXT(Sens!D{_psonly},"#,##0")&" 日圓、評等 "&Sens!H{_psonly}&"（基準 "&TEXT(Val!B{VR["tp"]},"#,##0")&"）。"')
rd("l4", '"AI 人力成本節省（ai_dev，A／B／C 3%／1.5%／0.5%）與 AI 營收增量（ai_up）：公司未量化；可證偽：每名員工人事＋研發成本與員工數的逐季變化。"')
rd("sp4", '""')
rd("h_na", '"不適用說明"', formula=True)
rd("na1", '"不適用：Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics 對照：Nexon 不自建 AI 算力，AI 成本以向模型商購買的 token 計（員工使用的 AI 工具）。"')
rd("na2", '"不適用：三層協調（Coord 頁、對帳中旗標、兩讀數）：非 Siliconomics 覆蓋。"')
rd("na3", '"股數：選擇權庫藏股法（12.14 百萬股、履約價 2,227，特別股利調整後原檔未取得）；無償新股預約權 2.754 百萬股全額計入；ASR、可轉債：無。淨債務：借款為零、租賃負債全額 31.6 十億日圓（2026-09-30）、其他存款計入現金、權益法投資與其他公允價值投資計入非營業投資（183.5）、保證金與受限預金不計；已宣告未付特別股利自股權價值扣除。"')
rd("na4", '"本版未做先驗。股票薪酬占營收實測 0.93%（FY2025 權益交割型），G13 延伸期收斂不適用。"')
rd("unit", '"本次產業的單位經濟原型（遊戲，免費遊玩加道具內購）：營收恆等式＝Σ 標題（MAU × 付費率 × ARPPU）；公司只揭露主要 PC 與主機基本免費遊戲的 MAU、付費人數、付費率與 ARPPU（標題範圍與期間單位未定義、水準與營收分項對不起來），故模型採地區營收的量的路徑與價格因子；AI 增量＝人事與研發成本節省與營運加速的營收增量；AI 侵蝕＝AI 生成內容增加供給造成 ARPPU 與注意力下降；推論成本＝員工使用的 AI 工具。變數待 unit_economics 擴充；詳見 repo README。"')
rd("nf", '"未找到／未查：開發人員數（只揭露全體員工數）、資本化開發成本；AI 營收、AI 專案成本與推論成本、因 AI 減少之人數；單一 IP 絕對營收（只有年增率與三大 IP 合計）；FY2021–FY2023 地區營收與平台營收（只有 FY2024、FY2025 與季度）；FY2021–FY2022 營業利益；FY2024 以前人事費；選擇權特別股利調整後的履約價；EPS 與營收的 Q3 決算後共識；盈餘型同業倍數。"')
rd("sp5", '""')
rd("h_ws", '"工作表：README、In、Hist、PL、CF、Val、Recon、RevDCF、Sens、Sources"', formula=True)
RD.column_dimensions["A"].width = 160; RD.column_dimensions["B"].width = 16; RD.column_dimensions["C"].width = 50; RD.column_dimensions["D"].width = 40
# ================= Sources =================
SO["A1"] = "Sources — 來源與版本"
SO["A2"] = "Tokenomics 快照"; SO["B2"] = f"{TKV}（{TK['source']['file']}；commit {TK['source']['commit'][:8]}；擷取 {TK['source']['extractedAt']}；names：data/tk_names.txt；重現檢查 import_tokenomics.py --check）"
SO["A3"] = "事實總帳"; SO["B3"] = f"data/facts_nexon.csv／json（{len(FJ)} 列）；研究包 data/research_nexon.md"
SO["A4"] = "公開資料局限"; SO["B4"] = "決算說明資料、連結業績文件、有價證券報告書、H1 決算短信經 WebFetch 摘要模型轉錄，PDF 原文未逐字人工核對；2026 年第 3 季決算短信已於 v0.3 補核；資料商只作第二來源。"
dn("tk_version_note", "Sources!$B$2")
# ================= 輸出 =================
def split_lits(f, mx=240):
    def rp(m):
        s = m.group(1)
        if len(s) <= mx: return m.group(0)
        parts = [s[i:i + mx] for i in range(0, len(s), mx)]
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
