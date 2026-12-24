# Capcom（東證 9697）個股模型 v0.2（遊戲次產業樣板；自建命題＝開發成本下降 × IP 定價權；官方報告分部＝Digital Contents／Arcade Operations／Amusement Equipments／Other）
# 用法：python3 build_capcom.py raw.xlsx [--sens sens.json] [--set 鍵=值 ...]；再以 LibreOffice 重算（make_v01.sh）。
# 金額：十億日圓（¥B）；銷售本數：百萬本；股數：百萬股；每股與每本單價：日圓。FY＝3 月制，以結束年標示（FY2027＝2026-04～2027-03）。評價日 2026-09-30（最近可得資產負債表）。
# 本版未做先驗（工作單 G 節）。Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics、三層協調：不適用（見 README）。
# 命題模組（銷售本數×單價；開發人員×單位成本×在製週期）為自建，標「待 unit_economics 擴充」。
import sys, os, re, json, argparse, hashlib, datetime, importlib.util
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
HERE = os.path.dirname(os.path.abspath(__file__))
ap = argparse.ArgumentParser(); ap.add_argument("out"); ap.add_argument("--sens"); ap.add_argument("--set", action="append", default=[])
A = ap.parse_args()
_pxp = os.path.join(HERE, "..", "data", "tools", "px.py")
_pxs = importlib.util.spec_from_file_location("swai_px", _pxp); PX = importlib.util.module_from_spec(_pxs); _pxs.loader.exec_module(PX)
PXC = PX.close("CAPCOM"); PXR = PX.rf("JP")          # 全批統一市場輸入（G14）；不寫死。匯率 fx／fx_26 為公司半期平均假設，不讀即期資料
PXDS = PXC["date"]; PXDD = datetime.date.fromisoformat(PXDS)
OVR = {k: float(v) for k, v in (s.split("=", 1) for s in A.set)}   # px_date 以 YYYYMMDD 指定（拆解表的舊日期案）
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
import re as _re
_wd = lambda a, b: sum(1 for i in range(1, (b - a).days + 1) if (a + datetime.timedelta(days=i)).weekday() < 5)   # 相差營業日（只扣週末，同 NETWORKDAYS−1）
RF_LAG = _wd(datetime.date.fromisoformat(PXR["date"]), datetime.date.fromisoformat(PXC["date"]))
RF_FLAG = f"較現價日早 {RF_LAG} 個營業日，" + ("逾 2 個營業日門檻，標示逾期" if RF_LAG > 2 else "未逾期")
RF_NOTE = _re.sub(r"，早現價日[^。]*。", "。", PXR["note"] or "")   # 共用檔備註的「早現價日」是對該檔擷取時的現價日，這裡改用本檔現價日計算
VER = "v0.3"; VDATE = "2026-12-24"
def _bid():
    h = hashlib.sha256()
    for fn in ["build_capcom.py", "data/facts_capcom.json", "data/tokenomics_snapshot_v22.0.json", "../data/relmult_hist/out/capcom.json", f"../data/relmult_hist/out/peer_ps_{PX.DATE}_capcom.json", "../data/tools/px.py", os.path.relpath(PX.CLOSES_FILE, HERE), os.path.relpath(PX.PARAMS_FILE, HERE)]:
        h.update(fn.encode()); h.update(open(os.path.join(HERE, fn), "rb").read())
    return f"capcom-{VER}-{h.hexdigest()[:10]}"
BUILD_ID = _bid()
FJ = {x["id"]: x for x in json.load(open(os.path.join(HERE, "data/facts_capcom.json"), encoding="utf-8"))}
TK = json.load(open(os.path.join(HERE, "data/tokenomics_snapshot_v22.0.json"), encoding="utf-8"))
RM = json.load(open(os.path.join(HERE, "../data/relmult_hist/out/capcom.json"), encoding="utf-8"))["groups"]["all"]; RMS = RM["sens"]
PPF = f"peer_ps_{PX.DATE}_capcom.json"
PP = json.load(open(os.path.join(HERE, "../data/relmult_hist/out", PPF), encoding="utf-8"))["companies"]["capcom"]; PPG = PP["groups"]["all"]; PPP = PPG["peers"]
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
HI["A1"] = "Hist — 歷史財務（金額 ¥B、銷售本數 百萬本、單價 日圓；公式只引用本頁；來源與標記見各列）。FY2022–FY2026（結束年；3 月制）＝C–G 欄"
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
SRC_IS = "決算短信 FY3/2026 與 Integrated Report 2025 十一年資料（pp.75–80）；FY3/2022–2024 營業成本取資料商（營收減毛利）"
hrow("rev", "合併營收", "¥B", fl("rev.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("cogs", "營業成本", "¥B", fl("cogs.fy{}"), "Verified", SRC_IS, 1000.0)
hrow("oi", "營業利益", "¥B", fl("oi.fy{}"), "Verified", "Integrated Report 2025 p.75；決算短信 FY3/2026", 1000.0)
hrow("pti", "稅前利益（FY2023、FY2024 為資料商約略值）", "¥B", [None] + fl("pti.fy{}", range(2023, 2027)), "Verified", "決算短信 FY3/2026；FY2023–24 資料商（Derived）", 1000.0)
hrow("ni", "歸屬母公司淨利", "¥B", fl("ni.fy{}"), "Verified", "Integrated Report 2025；決算短信 FY3/2026", 1000.0)
hrow("eps", "EPS（基本，已按 2024-03-28 一拆二調整；日圓）", "日圓", [None] + fl("eps.fy{}", range(2023, 2027)), "Verified", "決算短信 FY3/2026；FY2023–24 資料商分割調整值", 1.0)
for z, k in (("Digital Contents", "dc"), ("Arcade Operations", "arc"), ("Amusement Equipments", "ae"), ("Other", "oth")):
    hrow("s_" + k, z, "¥B", fl(f"seg.{z}.fy" + "{}"), "Verified", "決算短信 FY3/2026（FY2025–26）；Integrated Report 2025 附表（FY2022–24）；分部合計與合併差 1–2 百萬日圓（公司揭露值四捨五入）", 1000.0)
hrow("ou_tot", "銷售本數合計（Digital Contents）", "百萬本", fl("u.tot.fy{}"), "Verified", "決算說明資料 FY3/2026 5 年表（萬本）")
hrow("u_new", "新作銷售本數", "百萬本", fl("u.new.fy{}"), "Verified", "同上")
hrow("u_cat", "舊作目錄銷售本數", "百萬本", fl("u.cat.fy{}"), "Verified", "同上")
hrow("u_dig", "數位銷售本數", "百萬本", fl("u.dig.fy{}"), "Verified", "同上")
hrow("u_phy", "實體銷售本數", "百萬本", fl("u.phy.fy{}"), "Verified", "同上")
hrow("dc_pkg", "Digital Contents 套裝（實體）銷售額", "¥B", fl("dc.pkg.fy{}"), "Verified", "決算說明資料（億日圓位）")
hrow("dc_dig", "Digital Contents 數位銷售額（含數位授權）", "¥B", fl("dc.dig.fy{}"), "Verified", "決算說明資料（億日圓位）")
hrow("dc_mob", "Digital Contents 手遊內容", "¥B", fl("dc.mob.fy{}"), "Verified", "決算說明資料（億日圓位）")
hrow("rd", "開發投資額（R&D investment）", "¥B", fl("rd.fy{}"), "Verified", "FY2022–24：Integrated Report 2025；FY2025–26：決算說明資料（FY2025 兩份文件差 1.2%，採說明資料口徑）")
hrow("wip", "遊戲軟體仕掛品（期末）", "¥B", fl("wip.fy{}"), "Verified", "Integrated Report 2025；決算短信 FY3/2026")
hrow("dev", "連結開發人員數（期末）", "人", [None, None, None] + fl("dev.fy{}", (2025, 2026)), "Verified", "決算說明資料 FY3/2026（FY2022–24 未找到）", 1.0)
hrow("da", "折舊攤銷", "¥B", fl("da.fy{}"), "Verified", "現金流量表（資料商與決算短信）")
hrow("capex", "資本支出（公司定義）", "¥B", [None] + fl("capex.fy{}", range(2023, 2027)), "Verified", "Integrated Report 2025（FY2023–25）；決算說明資料（FY2026）")
hrow("promo", "宣傳費", "¥B", [None] + fl("promo.fy{}", range(2023, 2027)), "Verified", "Integrated Report 2025；決算說明資料")
hrow("wc", "營運資金變動（現金流量表；負＝流出）", "¥B", [None] + fl("wc.fy{}", range(2023, 2027)), "Verified", "資料商彙總")
hrow("sga", "銷管費", "¥B", [None, None, None, fv("sga.fy2025"), fv("sga.fy2026")], "Verified", "決算短信 FY3/2026", 1000.0)
hrow("defr", "Digital Contents 遞延收益影響額（＋當年度認列／−遞延）", "¥B", [None, None, None] + fl("dc.defr.fy{}", (2025, 2026)), "Verified", "決算說明資料（億日圓位）")
HI.column_dimensions["A"].width = 40; HI.column_dimensions["I"].width = 70
def HC(key, y): return f"Hist!{'CDEFG'[y - 2022]}{HR[key]}"
for key, rr in HR.items():
    for y in Y5:
        pass
for nm_, key_ in (("h_rev26", ("rev", 2026)), ("h_rd26", ("rd", 2026)), ("h_wip26", ("wip", 2026)), ("h_dev26", ("dev", 2026)), ("h_dcdig26", ("dc_dig", 2026)),
                  ("h_dcpkg26", ("dc_pkg", 2026)), ("h_udig26", ("u_dig", 2026)), ("h_uphy26", ("u_phy", 2026)), ("h_cogs26", ("cogs", 2026)), ("h_sga26", ("sga", 2026)), ("h_promo26", ("promo", 2026)),
                  ("h_dc26", ("s_dc", 2026)), ("h_arc26", ("s_arc", 2026)), ("h_ae26", ("s_ae", 2026)), ("h_oth26", ("s_oth", 2026)), ("h_rd25", ("rd", 2025)), ("h_dev25", ("dev", 2025)),
                  ("h_mob26", ("dc_mob", 2026)), ("h_wip25", ("wip", 2025))):
    dn(nm_, "Hist!$" + "CDEFG"[key_[1] - 2022] + "$" + str(HR[key_[0]]))
# ================= In =================
IN["A1"] = "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁、不進目標價；情境 A／B／C 的驅動見最後一節「情境驅動對照」）。金額 ¥B；銷售本數 百萬本；股數百萬股；每股與每本單價 日圓。標記：Verified／Interested-party／Analogy／Assumed／Derived（Analogy、Assumed 給低／高區間；分配類參數對合併營收無影響者不給區間，見 README）"
IN["A2"] = f"事實總帳 data/facts_capcom.csv；Tokenomics {TKV} 快照 data/tokenomics_snapshot_v22.0.json（只讀 IF_ 名稱）。評價日 2026-09-30、股價基準日 {PXDS}（讀 software_ai/data/px/closes_{PX.DATE}.csv，經 data/tools/px.py）。會計年度以結束年標示（FY2027＝2026-04～2027-03）。"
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
inp("data_date", "資料截止日", "日期", None, D(2026, 12, 3), None, "Derived", "本代理讀取日（財報實績仍為 2026-09-30；市場輸入 2026-12-02）")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDD, None, "Verified", f"software_ai/data/px/closes_{PX.DATE}.csv 列 CAPCOM（{PXDS}）")
inp("val_date", "評價日（最近可得資產負債表日：2026Q2 末）", "日期", None, D(2026, 9, 30), None, "Verified", fsrc("cash.h127"))
inp("tp_date", "目標時點＝EDATE(股價基準日,12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "原則第 10 節第 26 條")
inp("px", f"現價（{PXDS} 收盤）", "日圓", None, PXC["close"], None, "Verified", f"software_ai/data/px/closes_{PX.DATE}.csv 列 CAPCOM（{PXDS}；Yahoo Finance 日線收盤，未還原股利，經 data/tools/px.py）", "v0.1 為 2026-11-27 收盤 4,321")
inp("sh_now", "流通股數（2026-09-30＝評價日；發行 533.011 減庫藏 114.670，庫藏含員工持股信託）", "百萬股", None, fv("sh.out"), None, "Verified", fsrc("sh.out"), "2024-03-28 一拆二後股數不變；稀釋影響約 0.02%（FY3/2026 稀釋 EPS 130.47 對基本 130.50），RSU／選擇權未見重大揭露，不另加")
inp("cash_0", "現金及存款（2026-09-30；決算短信，百萬日圓位）", "¥B", None, fv("cash.h127"), None, "Verified", fsrc("cash.h127"), "2026-06-30 為 161.2；同日借款為零（資料商）")
inp("sec_0", "投資有價證券（2026-09-30 推估＝2026-03-31 餘額＋上半期購入；非營業資產）", "¥B", 0.0, f"={fv('sec.fy26')}+{fv('sec.buy.h127')}", fv("sec.fy26") + fv("sec.buy.h127"), "Derived", fsrc("sec.fy26") + "；" + fsrc("sec.buy.h127"), "期末餘額在決算短信併於投資其他資產「其他」（34.484 → 49.386，增 14.902，公司稱主因投資有價證券增加），未單列；未計公允價值變動；待半期報告書核實。計入股權價值；低案＝不計")
inp("fin_lease", "租賃負債（2026-03-31；融資性質；營業租賃不另計）", "¥B", None, fv("lease.fy26"), None, "Verified", fsrc("lease.fy26"), "借款 2026-03-31 起為零")
inp("debt_0", "借款（2026-09-30；資料商彙總為零）", "¥B", None, fv("debt.h127"), None, "Verified", fsrc("debt.h127"))
inp("mi_0", "非控制權益（2026-09-30）", "¥B", None, fv("mi.h127"), None, "Verified", fsrc("mi.h127"), "G8：只在 DCF 股權橋扣一次；Comparable 用市值口徑的 P/S，不再扣（v0.3 更正）")
inp("div_pay", "已宣告未付中間股利（每股 23 日圓 × 流通股；2026-09-29 除息，2026-11-16 起支付；現金 cash_0 內含）", "¥B", None, "=23*sh_now/1000", None, "Derived", fsrc("dps.fy27f"), "評價日現金含此筆，對除息後股東不屬於估值，從股權價值扣除")
inp("div_int", "中間股利（每股；FY2027）", "日圓", None, 23.0, None, "Interested-party", fsrc("dps.fy27f"), "公司公告金額，已除息")
sec("B. 命題模組（自建，待 unit_economics 擴充）：Digital Contents ＝ 銷售本數（新作／舊作目錄）× 平均售價（數位比率、價格與折扣）")
inp("fx", "USD/JPY（FY2027 起全期持平；取 FY2027 上半期平均）", "日圓/US$", 140.0, fv("fx.h127"), 165.0, "Verified", fsrc("fx.h127"), "低＝公司計畫假設 140（Interested-party）；高＝165")
inp("fx_26", "USD/JPY：FY2026 全年平均（上半期 148 Verified；下半期未找到）", "日圓/US$", 148.0, 151.0, 154.0, "Assumed", fsrc("fx.h126"), "FY2026 全年平均未找到，區間以上半期實績為下緣")
inp("os", "海外銷售本數占比（FY2026；匯率傳導係數）", "比率", None, fv("u.ovs.fy26"), None, "Verified", fsrc("u.ovs.fy26"), "日圓計價單價隨匯率的傳導以此近似")
inp("u_h1n", "FY2027 上半期新作銷售本數（實績）", "百萬本", None, fv("u.new.h127"), None, "Verified", fsrc("u.new.h127"), "Pragmata、Onimusha: Way of the Sword 等")
inp("u_h1c", "FY2027 上半期舊作目錄銷售本數（實績）", "百萬本", None, fv("u.cat.h127"), None, "Verified", fsrc("u.cat.h127"))
inp("h2n", "FY2027 下半期新作銷售本數（估）", "百萬本", 1.0, 3.0, 7.3, "Assumed", "公司未預告下半期新作量；已公布下半期發售：Dragon's Dogma 2 Dark Arisen、既有作 Switch 2 版", "上緣＝公司計畫隱含值（全年 12.0 減上半期 4.68）；下緣＝無大型新作")
inp("h2c", "FY2027 下半期舊作目錄 ÷ 上半期舊作目錄", "倍", 0.70, 0.90, 1.10, "Assumed", "FY2023–26 下半期對上半期比：0.83、1.06、1.08、1.16（事實總帳 5 年表衍生）", "上半期含 Pragmata 後續與 Requiem 效應，取 0.90")
inp("nb", "FY2028 新作銷售本數（常態；FY2022–26 五年平均 10.5）", "百萬本", 8.0, 10.5, 13.0, "Derived", "決算說明資料 5 年表：8.6、12.4、9.6、12.4、9.6 百萬本平均", "五年無趨勢（標準差約 1.6）；常態值為判斷")
inp("gn", "新作銷售本數年增（FY2029 起）", "比率", -0.03, 0.0, 0.04, "Assumed", "五年無趨勢；開發人員年增 4–6% 為上緣依據", "")
inp("gc_28", "舊作目錄銷售本數年增（FY2028）", "比率", 0.04, 0.10, 0.18, "Assumed", "FY2023–26 目錄年增 22%、24%、9%、25%；FY2027 估約 +23%", "FY2027 上半期目錄 32.18 百萬本已高於 FY2024 全年 36.3 的 89%")
inp("fade_c", "舊作目錄年增逐年衰減係數（FY2029 起）", "倍", 0.65, 0.80, 0.90, "Assumed", "無公開證據；舊作基數大、增量依賴新作轉入", "")
inp("dr_27", "數位銷售本數占比（FY2027）", "比率", 0.92, 0.935, 0.95, "Assumed", "上半期 92.4%（Verified）、FY2026 93.0%；FY2023–26：89.4%、90.1%、90.1%、93.0%", "")
inp("dr_step", "數位占比年增（FY2028 起，pp）", "pp", 0.0, 0.005, 0.01, "Assumed", "FY2024–26 年增約 0–3pp 且漸緩", "")
inp("dr_cap", "數位占比上限", "比率", 0.95, 0.97, 0.98, "Assumed", "實體銷售本數 FY2022 800 萬→FY2026 413 萬，仍有日本與禮品需求", "")
inp("asp_d26", "數位單價（FY2026；數位銷售額 ÷ 數位銷售本數）", "日圓/本", None, "=h_dcdig26*1000/h_udig26", None, "Derived", "Hist 頁：FY2022–26 為 2,167／2,072／2,343／2,217／2,287（無趨勢）", "含數位授權與遞延收益影響")
inp("asp_p26", "實體單價（FY2026；套裝銷售額 ÷ 實體銷售本數）", "日圓/本", None, "=h_dcpkg26*1000/h_uphy26", None, "Derived", "Hist 頁：FY2022–26 為 3,750／4,091／4,251／3,502／3,923", "")
inp("pi", "IP 定價權：單價年變動（排除匯率與 AI 侵蝕；FY2028 起）", "比率", -0.04, 0.0, 0.03, "Assumed", "數位單價五年無趨勢（2,072–2,343）；公司稱定價與品牌策略以五年為視野（" + fsrc("goal.100m") + "）", "承重 Assumed；可證偽：每本單價（Hist 頁）與新作定價（US$69.99 級）")
inp("mob_27", "手遊內容營收（FY2027；上半期 1.2×2）", "¥B", 1.2, 2.4, 3.6, "Derived", fsrc("dc.mob.h127"), "FY2022–26：4.2、2.8、3.5、3.4、2.3")
inp("g_mob", "手遊內容年增（FY2028 起）", "比率", -0.10, 0.0, 0.10, "Assumed", "無證據", "")
inp("dlt", "目錄單價相對新作單價（只用於新作／目錄隱含拆分）", "倍", None, 0.65, None, "Assumed", "公司未揭露新作與目錄各自營收；數位單價與新作占比五年呈反向（資料不支持新作單價較高的假設）", "分配類，不改 Digital Contents 合計與合併營收")
sec("C. 命題模組：開發成本側＝開發人員數 × 每人單位成本 × AI 節省；在製週期＝遊戲軟體仕掛品 ÷ 開發投資額")
inp("dev_h1", "連結開發人員數（2026-09-30）", "人", None, fv("dev.h127"), None, "Verified", fsrc("dev.h127"), "FY2026 末 3,011；公司計畫 FY2027 末 3,180（Interested-party，不作基準）")
inp("h2_hire", "FY2027 下半期開發人員淨增", "人", 0.0, 40.0, 80.0, "Assumed", "上半期淨增 138（3,011→3,149）；公司計畫全年末 3,180", "")
inp("gd", "開發人員年增（FY2028 起）", "比率", 0.02, 0.04, 0.06, "Assumed", "FY2026 +5.8%、FY2027 上半期對去年同期 +4.4%", "")
inp("cdev_26", "每名開發人員年開發投資額（FY2026；開發投資額 ÷ 期末開發人員）", "百萬日圓", None, "=h_rd26*1000/h_dev26", None, "Derived", "FY2025 17.18 → FY2026 18.20（+5.9%）", "含外包與工具；＝每人月成本約 1.5 百萬日圓")
inp("w", "每人開發成本年增（含薪資、外包與工具）", "比率", 0.03, 0.05, 0.07, "Assumed", "FY2026 +5.9%（Derived）", "")
inp("wip_y26", "在製週期：遊戲軟體仕掛品 ÷ 開發投資額（FY2026，年）", "年", None, "=h_wip26/h_rd26", None, "Derived", "FY2022–26：1.04、1.02、0.91、1.00、1.00", "近乎一年的開發投資額停在製品中")
inp("oc_r", "其他營業成本率（營業成本扣開發成本轉入後 ÷ 營收；FY2026 實績，全期持平）", "比率", 0.165, "=(h_cogs26-(h_rd26-(h_wip26-h_wip25)))/h_rev26", 0.19, "Derived", "FY2023–26：17.2%、16.6%、18.9%、18.3%（開發成本轉入＝開發投資額減仕掛品增加，恆等式，上界）", "含街機營運、柏青嫂製造、平台費用等；改善路徑無證據，只放 Sens")
inp("promo_r", "宣傳費率（FY2026 實績，全期持平）", "比率", 0.040, "=h_promo26/h_rev26", 0.062, "Derived", "FY2023–26：4.2%、4.9%、6.0%、4.8%", "")
inp("sga_r", "其他銷管費率（銷管費扣宣傳費；FY2026 實績，全期持平）", "比率", 0.120, "=(h_sga26-h_promo26)/h_rev26", 0.145, "Derived", "FY2024–26：13.2%、13.4%、13.1%（五年規模經濟證據不足，G3 第 1 條：持平）", "")
inp("nonop", "營業外收支淨額（年）", "¥B", -3.0, 0.0, 3.0, "Assumed", "FY2025 −0.1、FY2026 −1.2（社會貢獻費用 3.1、利息收入 1.5）；上半期 FY2027 +0.4", "")
sec("D. 其他分部（Arcade Operations、Amusement Equipments、Other）")
inp("arc_h1", "Arcade Operations 營收（FY2027 上半期實績）", "¥B", None, fv("seg.Arcade Operations.h127") / 1000, None, "Verified", fsrc("seg.Arcade Operations.h127"), "店舖 63（去年同期 57）、同店 120%")
inp("arc_h2_26", "Arcade Operations 營收（FY2026 下半期＝全年減上半期）", "¥B", None, (fv("seg.Arcade Operations.fy2026") - fv("seg.Arcade Operations.h126")) / 1000, None, "Derived", fsrc("seg.Arcade Operations.fy2026"))
inp("g_arc_h2", "Arcade Operations FY2027 下半期年增", "比率", 0.0, 0.10, 0.20, "Assumed", "上半期 +26%（店舖 +10%、同店 +20%）；同店係數回歸為假設", "")
inp("g_arc", "Arcade Operations 年增（FY2028 起）", "比率", 0.0, 0.05, 0.10, "Assumed", "FY2023–26 年增 26%、24%、18%、13%（逐年放緩）", "")
inp("ae_h1", "Amusement Equipments 營收（FY2027 上半期實績）", "¥B", None, fv("seg.Amusement Equipments.h127") / 1000, None, "Verified", fsrc("seg.Amusement Equipments.h127"), "柏青嫂新作 4.1 萬台")
inp("ae_h2", "Amusement Equipments 營收（FY2027 下半期估）", "¥B", 2.0, 4.0, 6.0, "Assumed", "FY2026 下半期 2.6（全年減上半期）；機種發售時點決定，無預告", "")
inp("g_ae", "Amusement Equipments 年增（FY2028 起）", "比率", -0.15, 0.0, 0.10, "Assumed", "FY2022–26：5.7、7.8、9.0、15.6、17.8；機種驅動，無法預測", "")
inp("oth_h1", "Other 營收（FY2027 上半期實績；角色授權＋電競媒體）", "¥B", None, fv("seg.Other.h127") / 1000, None, "Verified", fsrc("seg.Other.h127"))
inp("oth_h2_26", "Other 營收（FY2026 下半期＝全年減上半期）", "¥B", None, (fv("seg.Other.fy2026") - fv("seg.Other.h126")) / 1000, None, "Derived", fsrc("seg.Other.fy2026"))
inp("g_oth", "Other 年增（FY2027 下半期對去年同期與 FY2028 起）", "比率", -0.05, 0.02, 0.08, "Assumed", "FY2027 上半期 −4.7%；FY2026 +25%", "")
sec("E. AI 推論成本（只讀 Tokenomics 快照；公司未揭露，且稱不把生成式 AI 素材實裝於遊戲內容，故為開發工具用量）")
tf, tc, td, tm = (TKI[n]["values"] for n in ("IF_TaskTokFresh", "IF_TaskTokCached", "IF_TaskTokDec", "IF_TaskTokMult"))
def blend(t): return (tf[0] * TKI[f"IF_PriceFresh_{t}"]["values"] + tc[0] * TKI[f"IF_PriceCached_{t}"]["values"] + td[0] * TKI[f"IF_PriceOut_{t}"]["values"]) / (tf[0] + tc[0] + td[0])
inp("chat_tok", "一般聊天每次請求總 token（新鮮＋快取＋decode）", "tok", None, tf[0] + tc[0] + td[0], None, "Derived", f"Tokenomics {TKV} IF_TaskTokFresh／Cached／Dec 第 1 欄加總（快照 data/tokenomics_snapshot_v22.0.json）")
inp("tok_mult", "每個開發工具任務的 token 倍數（相對一般聊天）", "倍", tm[1], tm[2], tm[3], "Analogy", f"Tokenomics {TKV} IF_TaskTokMult：0.1 小時任務 {tm[1]:.2f}、0.5 小時任務 {tm[2]:.1f}、2 小時任務 {tm[3]:.1f}", "公司未揭露（未找到）；以 0.5 小時人類任務類比")
inp("ptok", "向模型商購買的 token 市價（依一般聊天的新鮮／快取／輸出 token 比例混合；Luna／Terra／Sol 三層）", "US$/百萬 token", blend("Luna"), blend("Terra"), blend("Sol"), "Analogy", f"Tokenomics {TKV} IF_PriceFresh／Cached／Out（Luna／Terra／Sol）", "選哪一層屬類比；公司未揭露採用何種模型。全成本 IF_FullCostDefault 只是模型商成本下限，不用")
inp("tpd", "每名開發人員每年 AI 工具任務數", "任務/人年", 200.0, 1500.0, 6000.0, "Assumed", "公司未揭露（未找到）；僅稱已部分實際運用於開發各階段（" + fsrc("ai.scope") + "）", "承重度低：基準成本約占營收 0.01%；上緣 6,000 仍低於 0.1%")
sec("E2. 上半期實績（供 DCF 下半期欄與 Recon；FY2027 下半期＝全年模型值減上半期實績）")
inp("h1_rev", "FY2027 上半期營收（實績）", "¥B", None, fv("rev.h127") / 1000, None, "Verified", fsrc("rev.h127"))
inp("h1_rev_py", "FY2026 上半期營收（實績）", "¥B", None, fv("rev.h126") / 1000, None, "Verified", fsrc("rev.h126"))
inp("h1_oi", "FY2027 上半期營業利益（實績）", "¥B", None, fv("oi.h127") / 1000, None, "Verified", fsrc("oi.h127"))
inp("h1_oi_py", "FY2026 上半期營業利益（實績）", "¥B", None, fv("oi.h126") / 1000, None, "Verified", fsrc("oi.h126"))
inp("wip_h1", "遊戲軟體仕掛品（2026-09-30；100 百萬日圓位）", "¥B", None, fv("wip.h127"), None, "Verified", fsrc("wip.h127"), "FY2026 末 54.6；上半期增加 6.1")
sec("F. 稅、股東回饋與現金流")
inp("te", "有效稅率（稅前到歸屬淨利；FY2025 26.2%、FY2026 26.1%）", "比率", 0.25, 0.262, 0.30, "Derived", "決算短信 FY3/2026：所得稅 19,314 ÷ 稅前 73,934", "")
inp("payout", "配息率（占歸屬淨利）", "比率", 0.30, 0.345, 0.45, "Derived", fsrc("payout.fy26"), "FY2025、FY2026 皆 34.5%；公司 FY2027 預告 46 日圓（Interested-party）")
inp("bb", "庫藏股買回（每年）", "¥B", 0.0, 0.0, 20.0, "Assumed", "FY2024–26 現金流量表買回為 0（資料商）；FY2023 13.6", "")
inp("capex_r", "資本支出占營收", "比率", 0.045, 0.065, 0.095, "Derived", "FY2023–26：7.6%、4.4%、4.9%、9.1%（四年平均 6.5%）；FY2027 公司計畫 9.8%（Interested-party，新開發棟 2027 完工）", "")
inp("dan_r", "折舊攤銷占營收", "比率", 0.020, 0.027, 0.035, "Derived", "FY2023–26：2.73%、2.77%、2.76%、2.66%", "")
inp("nwc_k", "非仕掛品營運資金增加 ÷ 營收增量（仕掛品增加另列）", "倍", 0.10, 0.29, 0.55, "Derived", "FY2023–26 合計：現金流量表營運資金變動 −24.7（扣仕掛品增加後）÷ 營收增量 85.4＝0.29；含遞延收益進出（FY2025 −19.8、FY2026 +12.3）", "")
inp("sbc_r", "未計入營業利益的股票薪酬占營收（Sens 用）", "比率", 0.0, 0.0, 0.003, "Assumed", "股票薪酬未單獨揭露（未找到）；員工股份給付權利 0.39 十億日圓", "基準 0")
sec("G. 折現率與目標價規則")
inp("rf", f"無風險利率（日本 10 年期公債，{PXR['date']}）", "比率", None, PXR["value"], None, PXR["tag"], PXR["source"], f"讀 market_params_{PX.DATE}.json；{RF_NOTE}{RF_FLAG}")
inp("beta_sa", "Beta：stockanalysis（5 年；本公司來源 1）", "—", None, fv("beta.sa"), None, "Verified", fsrc("beta.sa"))
inp("beta_inv", "Beta：investing.com（本公司來源 2）", "—", None, fv("beta.inv"), None, "Verified", fsrc("beta.inv"))
inp("beta_peer", "同業 Beta 中位數（七家；只作 Sens 對照，不是本公司 Beta 來源）", "—", None, 0.33, None, "Derived", "七家 5 年 Beta：0.21／0.38／0.33／0.11／0.28／0.57／0.92 中位數（事實總帳 peer.beta.*）", "DCF 規格第 2 節：β 採本公司兩個來源 Blume 調整後的中位數；同業中位只列 Sens 案 beta_peer_ref")
inp("beta", "Beta（本公司兩個來源 stockanalysis、investing 各做 Blume 調整〔0.67×原值＋0.33〕後取中位數）", "—", 0.46, "=MEDIAN(0.67*beta_sa+0.33,0.67*beta_inv+0.33)", 1.0, "Derived", "DCF 規格第 2 節；低＝兩來源較低者未調整（0.46）；高＝1.0（市場）")
inp("wacc_adj", "WACC 加減（Sens 用，基準 0）", "pp", -0.01, 0.0, 0.01, "Assumed", "DCF 規格第 4 節：WACC ±1pt")
inp("erp", "股權風險溢酬", "比率", 0.04, 0.05, 0.06, "Assumed", "DCF 規格預設 5%")
inp("g_tv", "永續成長率（RONIC＝WACC）", "比率", 0.01, 0.02, 0.03, "Assumed", "DCF 規格預設 3%、敏感度 2–4%；日圓名目取 2% 並寫明")
inp("w_dcf", "DCF 權重（Comparable 為 1 減本值）", "比率", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節預設各半")
RMSRC = "software_ai/data/relmult_hist/out/capcom.json（groups.all；方法 v2，2026-11-30 產出；窗口 2021-12-31～2026-09-30，20 季）"
# 相對倍數（統一規則 G3）：兩讀數幾何平均若落在本公司最近 20 季實際相對 P/S 的範圍外，夾回範圍邊界。
RMN, RMX = RM["ps_stats"]["min"], RM["ps_stats"]["max"]
inp("rm_geo", "相對倍數原始讀數（PS 與 PSG 兩讀數幾何平均 geo_base；未夾住）", "倍", None, RM["geo_base"], None, "Derived", RMSRC, "base_source：" + RM["base_source"])
inp("rm_min", "本公司相對 P/S 最近 20 季最低", "倍", None, RMN, None, "Derived", RMSRC, "ps_stats.min")
inp("rm_max", "本公司相對 P/S 最近 20 季最高", "倍", None, RMX, None, "Derived", RMSRC, "ps_stats.max")
inp("cm_adj", "相對倍數 rel_mult（本公司 ÷ 同業中位；geo_base 夾在最近 20 季相對 P/S 的最低與最高之間）", "倍", min(RM["geo_base"], RMN), "=MIN(MAX(rm_geo,rm_min),rm_max)", RMX, "Derived", RMSRC,
    "低＝未夾住的 geo_base（低於 20 季最低）；高＝20 季最高；Comparable 主腿為 P/S 口徑（G6）")
inp("rm_ps", "PS 相對值讀數（20 季中位數；Sens 案 ps_only）", "倍", None, RM["ps_reading"], None, "Derived", RMSRC, "PS＝市值÷TTM 營收；範圍 %.2f–%.2f" % (RM["ps_stats"]["min"], RM["ps_stats"]["max"]))
inp("rm_psg", "PSG 相對值讀數（12 季有效點；Sens 案 psg_only）", "倍", None, RM["psg_reading"], None, "Derived", RMSRC, "PSG＝PS÷TTM 營收年增(pt)；有效點剛好 12 季（門檻）")
inp("rm_psgm", "PSG 相對值中位數（12 季；未乘成長比）", "倍", None, RM["psg_stats"]["median"], None, "Derived", RMSRC, "PSG 讀數＝本值 × 成長比")
inp("rm_gco", "本公司 TTM 營收年增（%s；與同業中位同一季）" % RM["growth_ratio"]["quarter"], "比率", None, RM["growth_ratio"]["company_g"], None, "Derived", RMSRC, "TTM（NTM 未取得）")
inp("rm_gpe", "同業中位 TTM 營收年增（%s；方法 v2 取同業有值達門檻的最近季）" % RM["growth_ratio"]["quarter"], "比率", None, RM["growth_ratio"]["peer_median_g"], None, "Derived", RMSRC, "%d 家同業有該季資料點（門檻 %d；%s）" % (RM["growth_ratio"]["n_peers"], RM["growth_ratio"]["threshold"], RM["growth_ratio"]["quarter_rule"]))
inp("rm_gr", "成長比（本公司年增 ÷ 同業中位年增）", "倍", None, RM["growth_ratio"]["value"], None, "Derived", RMSRC, "解釋 PS 與 PSG 兩讀數分歧")
inp("rm_div", "兩讀數分歧度（|PS 讀數 − PSG 讀數| ÷ PS 讀數；divergence_gt_30pct＝" + str(RM["divergence_gt_30pct"]) + "）", "比率", None, RM["divergence"], None, "Derived", RMSRC, "超過 30% 要在 README 與 HTML 寫原因")
inp("sbc_ab", "SBC 加回對照：股票薪酬占營收（未找到；取員工股份給付權利攤提的上界近似 0.1%）", "比率", 0.0, 0.001, 0.003, "Assumed", "股票薪酬未單獨揭露；員工股份給付權利餘額 0.388 十億日圓（約 FY2026 營收 0.2%，為餘額非年費用）；低＝無（公司稱不重大者）；高＝0.3%（同 sbc_r 高案）", "只用於 Val 的對照列與落差分解；不進加權目標價；區間影響見 Recon 第 5 節")
PPSRC = f"software_ai/data/relmult_hist/out/{PPF}（companies.capcom；Derived：{PXDS} 收盤市值÷最新 TTM 營收；股數與 TTM 營收見 data/px/peer_fundamentals_{PX.DATE}.csv）"
TTMQ = {"NINTENDO": "TTM 營收季末 2026-09-30", "KONAMI": "TTM 營收 576,810 百萬日圓疑偏高（比 6-30 季表 TTM 526,237 高 9.6%，共用檔標「輸入值疑誤」；照實使用，P/S 可能低估）", "SQUAREENIX": "TTM 營收季末 2026-06-30（9-30 季未收錄）",
        "BANDAINAMCO": "TTM 營收季末 2026-06-30（9-30 季未收錄）", "KOEITECMO": "TTM 營收季末 2026-06-30（9-30 季未收錄）", "NEXON": "TTM 營收季末 2026-06-30 附近（共用檔：股數為推定、沿用）", "TTWO": "TTM 營收口徑與季表加總不一致（共用檔備註，原因未查明；沿用概覽頁）"}
for key, nm, tk in (("nint", "任天堂", "NINTENDO"), ("kona", "Konami", "KONAMI"), ("sqex", "Square Enix", "SQUAREENIX"), ("bnam", "Bandai Namco", "BANDAINAMCO"),
                    ("koei", "Koei Tecmo", "KOEITECMO"), ("nexo", "Nexon", "NEXON"), ("ttwo", "Take-Two", "TTWO")):
    stale = tk in PPG["stale"]
    gaap = "US GAAP" if tk == "TTWO" else "日本會計準則／IFRS（未逐家核對；P/S 不受會計準則差異影響）"
    inp("ps_" + key, f"同業 P/S（TTM）：{nm}（{PXDS}；{gaap}" + ("；逾期" if stale else "") + "）", "倍", None, PPP[tk], None, "Derived", PPSRC,
        f"價格日 {PXDS}，" + ("逾期" if stale else "未逾期") + f"；{TTMQ[tk]}")
inp("ps_med", "同業 P/S 中位數（七家；Comparable 主腿；Sens 案改為資料庫最近一季中位）", "倍", None, "=MEDIAN(ps_nint,ps_kona,ps_sqex,ps_bnam,ps_koei,ps_nexo,ps_ttwo)", None, "Derived", PPSRC, "資料庫 2026-09-30 季末中位（僅 %d 家有點）為 %.2f（對照案 ps_db）；G7；逾期家數 %d" % (PPG["db_last_quarter"]["n_peers"], PPG["db_last_quarter"]["median"], PPG["n_stale"]))
inp("ps_db", "對照：同業 P/S 資料庫最近一季（2026-09-30）中位數（Sens 案用）", "倍", None, PPG["db_last_quarter"]["median"], None, "Derived", PPSRC, "季末列，僅 %d 家同業有該季資料點，相對現價日逾期" % PPG["db_last_quarter"]["n_peers"])
inp("ps_cp", f"本公司 P/S（TTM；{PXDS}）", "倍", None, PP["own_ps"], None, "Derived", PPSRC, "TTM 營收＝FY2026 195.365＋上半期 FY2027 120.887−上半期 FY2026 81.152＝235.100 十億日圓")
inp("tp_wA", "情境權重 A", "比率", None, 0.25, None, "Assumed", "DCF 規格第 3 節預設 25／50／25")
inp("tp_wB", "情境權重 B", "比率", None, 0.50, None, "Assumed", "同上")
inp("tp_wC", "情境權重 C", "比率", None, 0.25, None, "Assumed", "同上")
inp("cons_tp", "賣方平均目標價（18 家；2026-11-20；上半期決算後，只作對照，不進模型）", "日圓", 3660, fv("cons.tp"), 5300, "Interested-party", fsrc("cons.tp"), "只作對照，不進模型；低／高＝2026-10-02 頁面最低／最高目標價", IV + "；賣方有維持客戶關係與評等立場的誘因")
sec("H. 情境專屬輸入（A 樂觀＝AI 效率高、侵蝕小；B 基準；C 保守）；分化依據＝AI 工具節省的強度與 AI 供給增加造成的單價與注意力侵蝕")
SCN_RNG = {'ai_dev': {'A': (0.015, 0.05), 'B': (0.005, 0.03), 'C': (0.0, 0.015)}, 'ai_cyc': {'A': (0.015, 0.05), 'B': (0.0, 0.03), 'C': (0.0, 0.015)}, 'aier': {'A': (0.0, 0.005), 'B': (0.0, 0.015), 'C': (0.005, 0.03)}, 'ai_att': {'A': (0.0, 0.005), 'B': (0.0, 0.02), 'C': (0.005, 0.04)}}   # 情境輸入的低／高：以相鄰情境值為界，最外側情境向外延伸（Assumed）
for s_, vals_ in (("ai_dev", (0.03, 0.015, 0.005)), ("ai_cyc", (0.03, 0.015, 0.0)), ("aier", (0.0, 0.005, 0.015)), ("ai_att", (0.0, 0.005, 0.02))):
    for L, v in zip("ABC", vals_):
        nm = {"ai_dev": "AI 工具對開發投資額的年節省率（FY2028 起，每年複利）", "ai_cyc": "AI 縮短在製週期（仕掛品 ÷ 開發投資額）的年降幅", "aier": "AI 生成內容供給增加造成的單價年侵蝕（FY2028 起）", "ai_att": "AI 供給增加造成注意力分流：舊作目錄年增減少（pp，FY2028 起）"}[s_]
        ev = {"ai_dev": "公司稱已部分實際運用、效率『需時間量化』（" + fsrc("ai.scope") + "）；節省幅度未揭露，三情境為假設",
              "ai_cyc": "公司未揭露開發週期變化；以仕掛品÷開發投資額（約 1.0 年）為代理", "aier": "AI 生成素材降低進入門檻、供給增加；Capcom 稱不實裝 AI 生成素材，侵蝕來自外部供給，幅度無證據",
              "ai_att": "同上；注意力分流以目錄年增減少表示，幅度無證據"}[s_]
        inp(f"{s_}_{L}", nm + f"（情境 {L}）", "比率", SCN_RNG[s_][L][0], v, SCN_RNG[s_][L][1], "Assumed", ev, "分化依據：A 樂觀（AI 效率高、供給侵蝕低）、C 保守")
SCN = [("scn_aidev", "AI 工具年節省率", "ai_dev"), ("scn_aicyc", "AI 縮短在製週期", "ai_cyc"), ("scn_aier", "AI 供給造成單價年侵蝕", "aier"), ("scn_aiatt", "AI 供給造成注意力分流", "ai_att"), ("scn_w", "情境權重", "tp_w")]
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
PL["A1"] = "PL — 三情境損益（¥B；GAAP＝日本會計準則財報口徑；會計年度 3 月制，FY2027＝2026-04～2027-03）。命題＝Digital Contents 的銷售本數（新作／舊作目錄）× 平均售價，與開發人員 × 每人開發成本 × AI 節省；分部＝公司四個報告分部。"
PL["A2"] = "AI 淨效果（營業利益 ¥B）＝開發成本節省 − (單價侵蝕＋注意力分流損失營收)×(1−變動成本率) − 推論成本；推論成本＝開發人員 × 每人任務數 × 每任務 token × token 市價（Tokenomics 快照）。FY2027E＝上半期實績進單位與其他分部，下半期為估。"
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
SEGL = [("dc", "Digital Contents"), ("arc", "Arcade Operations"), ("ae", "Amusement Equipments"), ("oth", "Other")]
def block(s):
    R[s] = {}
    PL.cell(nr(), 1, f"情境 {s}").font = BOLD
    P = lambda k, y: ref(s, k, y)
    pv = lambda k, y: ref(s, k, y - 1)
    row(s, "tt", "距 FY2027 年數", "年", lambda y: y - 2027, fmt="0")
    row(s, "un", "新作銷售本數", "百萬本", lambda y: ("=u_h1n+h2n" if y == 2027 else ("=nb" if y == 2028 else f"={pv('un', y)}*(1+gn)")), hist=lambda y: f"={HC('u_new', y)}", fmt="#,##0.00")
    row(s, "uc0", "舊作目錄銷售本數（無注意力分流對照路徑）", "百萬本", lambda y: ("=u_h1c*(1+h2c)" if y == 2027 else f"={pv('uc0', y)}*(1+gc_28*fade_c^({P('tt', y)}-1))"), hist=lambda y: f"={HC('u_cat', y)}", fmt="#,##0.00")
    row(s, "uc", "舊作目錄銷售本數", "百萬本", lambda y: (f"={P('uc0', y)}" if y == 2027 else f"={pv('uc', y)}*(1+MAX(gc_28*fade_c^({P('tt', y)}-1)-ai_att_{s},-0.5))"), hist=lambda y: f"={HC('u_cat', y)}", fmt="#,##0.00")
    row(s, "ut", "銷售本數合計", "百萬本", lambda y: f"={P('un', y)}+{P('uc', y)}", hist=lambda y: f"={P('un', y)}+{P('uc', y)}", fmt="#,##0.00", bold=True)
    row(s, "dr", "數位銷售占比", "比率", lambda y: ("=dr_27" if y == 2027 else f"=MIN(dr_cap,{pv('dr', y)}+dr_step)"), hist=lambda y: f"={HC('u_dig', y)}/{HC('ou_tot', y)}", fmt="0.0%")
    row(s, "ud", "數位銷售本數", "百萬本", lambda y: f"={P('ut', y)}*{P('dr', y)}", hist=lambda y: f"={HC('u_dig', y)}", fmt="#,##0.00")
    row(s, "up", "實體銷售本數", "百萬本", lambda y: f"={P('ut', y)}*(1-{P('dr', y)})", hist=lambda y: f"={HC('u_phy', y)}", fmt="#,##0.00")
    row(s, "fxf", "匯率傳導係數（1＋海外占比×(fx÷FY2026 平均−1)）", "倍", lambda y: "=1+os*(fx/fx_26-1)", hist=lambda y: 1, fmt="0.000")
    row(s, "pii", "IP 定價權累計係數（FY2028 起 (1+pi)^年數）", "倍", lambda y: f"=(1+pi)^{P('tt', y)}", hist=lambda y: 1, fmt="0.000")
    row(s, "eri", "AI 供給單價侵蝕累計係數 (1−aier)^年數", "倍", lambda y: f"=(1-aier_{s})^{P('tt', y)}", hist=lambda y: 1, fmt="0.000")
    row(s, "aspd", "數位單價", "日圓/本", lambda y: f"=asp_d26*{P('fxf', y)}*{P('pii', y)}*{P('eri', y)}", hist=lambda y: f"={HC('dc_dig', y)}*1000/{HC('u_dig', y)}", fmt="#,##0")
    row(s, "aspp", "實體單價", "日圓/本", lambda y: f"=asp_p26*{P('fxf', y)}*{P('pii', y)}*{P('eri', y)}", hist=lambda y: f"={HC('dc_pkg', y)}*1000/{HC('u_phy', y)}", fmt="#,##0")
    row(s, "rcon", "消費者營收（數位＋實體）", "¥B", lambda y: f"={P('ud', y)}*{P('aspd', y)}/1000+{P('up', y)}*{P('aspp', y)}/1000", hist=lambda y: f"={HC('dc_dig', y)}+{HC('dc_pkg', y)}")
    row(s, "mob", "手遊內容", "¥B", lambda y: ("=mob_27" if y == 2027 else f"={pv('mob', y)}*(1+g_mob)"), hist=lambda y: f"={HC('dc_mob', y)}")
    # 官方分部與命題子列
    r_dc = row(s, "r_dc", "Digital Contents", "¥B", lambda y: f"={P('rcon', y)}+{P('mob', y)}", hist=lambda y: f"={HC('s_dc', y)}", bold=True)
    row(s, "v_new", "新作（命題子列；隱含拆分）｜Digital Contents", "¥B", lambda y: f"=({P('r_dc', y)}-{P('mob', y)})*{P('un', y)}/({P('un', y)}+dlt*{P('uc', y)})", hist=lambda y: f"=({P('r_dc', y)}-{P('mob', y)})*{P('un', y)}/({P('un', y)}+dlt*{P('uc', y)})")
    row(s, "v_cat", "舊作目錄（命題子列；隱含拆分）｜Digital Contents", "¥B", lambda y: f"={P('r_dc', y)}-{P('mob', y)}-{P('v_new', y)}", hist=lambda y: f"={P('r_dc', y)}-{P('mob', y)}-{P('v_new', y)}")
    row(s, "v_mob", "手遊與其他（命題子列）｜Digital Contents", "¥B", lambda y: f"={P('mob', y)}", hist=lambda y: f"={P('mob', y)}")
    row(s, "r_arc", "Arcade Operations", "¥B", lambda y: ("=arc_h1+arc_h2_26*(1+g_arc_h2)" if y == 2027 else f"={pv('r_arc', y)}*(1+g_arc)"), hist=lambda y: f"={HC('s_arc', y)}", bold=True)
    row(s, "r_ae", "Amusement Equipments", "¥B", lambda y: ("=ae_h1+ae_h2" if y == 2027 else f"={pv('r_ae', y)}*(1+g_ae)"), hist=lambda y: f"={HC('s_ae', y)}", bold=True)
    row(s, "r_oth", "Other", "¥B", lambda y: ("=oth_h1+oth_h2_26*(1+g_oth)" if y == 2027 else f"={pv('r_oth', y)}*(1+g_oth)"), hist=lambda y: f"={HC('s_oth', y)}", bold=True)
    segsum = lambda y: "=" + "+".join(P("r_" + k, y) for k, _ in SEGL)
    row(s, "rev", "合併營收", "¥B", segsum, hist=segsum, bold=True)
    row(s, "chk1", "核對：分部合計 − 公司合併營收（歷史；公司揭露值四捨五入差 1–2 百萬日圓）", "¥B", None, hist=lambda y: f"={P('rev', y)}-{HC('rev', y)}", fmt="0.000")
    row(s, "chk2", "核對：命題子列合計 − 分部", "¥B", lambda y: f"=ABS({P('v_new', y)}+{P('v_cat', y)}+{P('v_mob', y)}-{P('r_dc', y)})", hist=lambda y: f"=ABS({P('v_new', y)}+{P('v_cat', y)}+{P('v_mob', y)}-{P('r_dc', y)})", fmt="0.000")
    # 開發成本側
    row(s, "devs", "連結開發人員數（期末）", "人", lambda y: ("=dev_h1+h2_hire" if y == 2027 else f"={pv('devs', y)}*(1+gd)"), hist=lambda y: (f"={HC('dev', y)}" if y >= 2025 else None), fmt="#,##0")
    row(s, "cdev", "每名開發人員年開發投資額（扣 AI 節省前）", "百萬日圓", lambda y: f"=cdev_26*(1+w)^({P('tt', y)}+1)", hist=lambda y: (f"={HC('rd', y)}*1000/{HC('dev', y)}" if y >= 2025 else None), fmt="#,##0.00")
    row(s, "aif", "AI 節省累計係數 (1−ai_dev)^年數", "倍", lambda y: f"=(1-ai_dev_{s})^{P('tt', y)}", hist=lambda y: 1, fmt="0.000")
    row(s, "rd", "開發投資額（開發人員 × 每人成本 × AI 節省係數）", "¥B", lambda y: f"={P('devs', y)}*{P('cdev', y)}*{P('aif', y)}/1000", hist=lambda y: f"={HC('rd', y)}", bold=True)
    row(s, "wipy", "在製週期（仕掛品 ÷ 開發投資額）", "年", lambda y: f"=wip_y26*(1-ai_cyc_{s})^{P('tt', y)}", hist=lambda y: f"={HC('wip', y)}/{HC('rd', y)}", fmt="0.000")
    row(s, "wip", "遊戲軟體仕掛品（期末）", "¥B", lambda y: f"={P('rd', y)}*{P('wipy', y)}", hist=lambda y: f"={HC('wip', y)}")
    row(s, "dwip", "仕掛品增加", "¥B", lambda y: f"={P('wip', y)}-{pv('wip', y)}", hist=lambda y: f"={HC('wip', y)}-{HC('wip', y - 1)}")
    row(s, "dcg", "開發成本轉入營業成本（開發投資額 − 仕掛品增加；恆等式，上界）", "¥B", lambda y: f"={P('rd', y)}-{P('dwip', y)}", hist=lambda y: f"={HC('rd', y)}-({HC('wip', y)}-{HC('wip', y - 1)})")
    row(s, "sav", "AI 開發成本節省（增量；無 AI 對照路徑 − 實際）", "¥B", lambda y: f"={P('devs', y)}*{P('cdev', y)}/1000-{P('rd', y)}")
    row(s, "ero", "AI 供給單價侵蝕損失營收", "¥B", lambda y: f"={P('rcon', y)}*(1/{P('eri', y)}-1)")
    row(s, "att", "AI 供給注意力分流損失營收（目錄本數差 × 平均單價）", "¥B", lambda y: f"=({P('uc0', y)}-{P('uc', y)})*({P('dr', y)}*{P('aspd', y)}+(1-{P('dr', y)})*{P('aspp', y)})/1000")
    row(s, "inf", "AI 推論成本（開發工具）", "¥B", lambda y: f"={P('devs', y)}*tpd*chat_tok*tok_mult*ptok/1000000*fx/1000000000", fmt="#,##0.0000")
    row(s, "ain", "AI 淨效果（營業利益；節省 − 侵蝕×(1−變動成本率) − 推論成本）", "¥B", lambda y: f"={P('sav', y)}-({P('ero', y)}+{P('att', y)})*(1-oc_r-promo_r)-{P('inf', y)}", bold=True)
    row(s, "inf_r", "推論成本占營業成本", "比率", lambda y: None, fmt="0.000%")
    row(s, "cogs", "營業成本", "¥B", lambda y: f"={P('dcg', y)}+oc_r*{P('rev', y)}+{P('inf', y)}", hist=lambda y: f"={HC('cogs', y)}")
    row(s, "gp", "毛利", "¥B", lambda y: f"={P('rev', y)}-{P('cogs', y)}", hist=lambda y: f"={P('rev', y)}-{P('cogs', y)}")
    row(s, "opx", "營業費用（銷管費：宣傳費＋其他）", "¥B", lambda y: f"=(promo_r+sga_r)*{P('rev', y)}", hist=lambda y: f"={P('gp', y)}-{HC('oi', y)}")
    row(s, "oi", "營業利益", "¥B", lambda y: f"={P('gp', y)}-{P('opx', y)}", hist=lambda y: f"={HC('oi', y)}", bold=True)
    row(s, "non", "營業外收支淨額", "¥B", lambda y: "=nonop", hist=lambda y: f"={HC('pti', y)}-{HC('oi', y)}")
    row(s, "pti", "稅前利益", "¥B", lambda y: f"={P('oi', y)}+{P('non', y)}", hist=lambda y: f"={HC('pti', y)}")
    row(s, "tax", "所得稅（含非控制權益，微小）", "¥B", lambda y: f"={P('pti', y)}*te", hist=lambda y: f"={HC('pti', y)}-{HC('ni', y)}")
    row(s, "ni", "歸屬母公司淨利", "¥B", lambda y: f"={P('pti', y)}-{P('tax', y)}", hist=lambda y: f"={HC('ni', y)}", bold=True)
    row(s, "sh", "流通股數（年底）", "百萬股", lambda y: ("=sh_now-bb*0.5/px" if y == 2027 else f"={pv('sh', y)}-bb/(px*1.05^{P('tt', y)})"), fmt="#,##0.00")
    PL[f"F{R[s]['sh']}"] = "=sh_now"
    row(s, "eps", "EPS（日圓）", "日圓", lambda y: f"={P('ni', y)}*1000/(({pv('sh', y)}+{P('sh', y)})/2)", hist=lambda y: (f"={HC('eps', y)}" if y >= 2023 else None), fmt="#,##0.0")
    row(s, "dps", "每股股利（日圓）", "日圓", lambda y: f"=payout*{P('eps', y)}", fmt="#,##0.0")
    row(s, "div", "股利支出", "¥B", lambda y: f"={P('dps', y)}*(({pv('sh', y)}+{P('sh', y)})/2)/1000")
    fcfx = lambda y, s=s: f"(dan_r-capex_r)*{ref(s, 'rev', y)}-{ref(s, 'dwip', y)}-nwc_k*({ref(s, 'rev', y)}-{ref(s, 'rev', y - 1)})"
    row(s, "fcf", "自由現金流（淨利＋折舊攤銷 − 資本支出 − 仕掛品增加 − 其他營運資金增加）", "¥B", lambda y: f"={P('ni', y)}+{fcfx(y)}")
    row(s, "fcfd", "自由現金流扣股利", "¥B", lambda y: f"={P('fcf', y)}-{P('div', y)}", bold=True)
    row(s, "nopat", "NOPAT（營業利益扣未計股票薪酬後 ×(1−稅率)）", "¥B", lambda y: f"=({P('oi', y)}-sbc_r*{P('rev', y)})*(1-te)")
    row(s, "fcff", "FCFF（NOPAT＋折舊攤銷 − 資本支出 − 仕掛品增加 − 其他營運資金增加）", "¥B", lambda y: f"={P('nopat', y)}+{fcfx(y)}", bold=True)
    only27 = lambda f: (lambda y: f if y == 2027 else None)
    row(s, "h2rev", "FY2027 下半期營收（評價日後；全年模型值減上半期實績）", "¥B", only27(f"={P('rev', 2027)}-h1_rev"))
    row(s, "h2oi", "FY2027 下半期營業利益（全年模型值減上半期實績）", "¥B", only27(f"={P('oi', 2027)}-h1_oi"))
    row(s, "h2nopat", "FY2027 下半期 NOPAT（(營業利益−未計股票薪酬)×(1−稅率)）", "¥B", only27(f"=({P('h2oi', 2027)}-sbc_r*{P('h2rev', 2027)})*(1-te)"))
    row(s, "h2dwip", "FY2027 下半期仕掛品增加（FY2027 年底模型值減 2026-09-30 實績）", "¥B", only27(f"={P('wip', 2027)}-wip_h1"))
    row(s, "h2fcff", "FY2027 下半期 FCFF（DCF 評價日後第一欄；折舊與資本支出按下半期營收，營運資金按下半期營收對去年同期增量）", "¥B",
        only27(f"={P('h2nopat', 2027)}+(dan_r-capex_r)*{P('h2rev', 2027)}-{P('h2dwip', 2027)}-nwc_k*({P('h2rev', 2027)}-(h_rev26-h1_rev_py))"), bold=True)
    row(s, "h2old", "對照：舊法全年 FCFF × 評價日後年數比例（0.4986；v0.1 前版口徑，不進估值）", "¥B", only27(f"={P('fcff', 2027)}*(DATE(2027,3,31)-val_date)/365"))
    for y in FC: PL[f"{cl(y)}{R[s]['inf_r']}"] = f"={P('inf', y)}/{P('cogs', y)}"; PL[f"{cl(y)}{R[s]['inf_r']}"].number_format = "0.000%"
    cur[0] += 1
for s in "ABC": block(s)
PL.cell(cur[0], 1, "標準損益表（情境 B 基準；日本會計準則，財報口徑；歷史 EPS 為基本 EPS，已按 2024-03-28 一拆二調整）").font = BOLD; cur[0] += 1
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
isr("eps", "EPS（日圓；預測為完全稀釋口徑，稀釋影響約 0.02%）", "日圓", lambda y: f"={pb('eps', y)}")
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
CF["A1"] = "CF — 收支關卡（自由現金流扣股利，FY2027–FY2031 合計；原則第 10 節第 55、63 條）。口徑：淨利＋折舊攤銷 − 資本支出 − 仕掛品增加 − 其他營運資金增加，扣股利；庫藏股買回另列不扣。"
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
vr("rf", "無風險利率 rf", "=rf", fmt="0.00%", note=f"日本 10 年期公債 {PXR['date']}（財務省；{RF_FLAG}）；讀 market_params_{PX.DATE}.json")
vr("ke", "股權成本 ke＝rf＋β×ERP", "=rf+beta*erp", fmt="0.00%")
vr("wacc", "WACC（無借款，權重全為股權；含 wacc_adj）", "=B%d+wacc_adj" % VR["ke"], fmt="0.00%", note="kd 不適用：2026-03-31 起借款為零；租賃負債 5.1 十億日圓占比 0.3%，略")
vr("ronic", "RONIC（＝WACC，新投資價值中性）", "=B%d" % VR["wacc"], fmt="0.00%")
vr("stub", "評價日到 FY2027 年底（2027-03-31）的年數", "=(DATE(2027,3,31)-val_date)/365", fmt="0.000")
vr("ytp", "評價日到目標時點的年數", "=(tp_date-val_date)/365", fmt="0.000")
W_, KE, ST, YT, G = f"$B${VR['wacc']}", f"$B${VR['ke']}", f"$B${VR['stub']}", f"$B${VR['ytp']}", "g_tv"
def pvx(s):
    t = [f"PL!{ref(s, 'h2fcff', 2027)}/(1+{W_})^({ST}/2)"]
    for y in range(2028, 2033): t.append(f"PL!{ref(s, 'fcff', y)}/(1+{W_})^({ST}+{y - 2028}+0.5)")
    return "=" + "+".join(t)
vr("pvx", "明確期 FCFF 現值（評價日後到 FY2027 年底＝下半期單獨一欄，用模型下半期損益；FY2028 起整年）", *v3(pvx), fmt="#,##0.0", note="DCF 規格第 1 節：評價日後未滿一年的期間單獨一欄；下半期 FCFF＝PL 頁 h2fcff（全年模型值減上半期實績，不用全年×年數比例；上半期異常強，比例分配會高估下半期）；期中折現")
vr("tv", "終值 FY2033 NOPAT×(1−g÷RONIC)÷(WACC−g)", *v3(lambda s: f"=PL!{ref(s, 'nopat', 2032)}*(1+{G})*(1-{G}/$B${VR['ronic']})/({W_}-{G})"), fmt="#,##0.0")
vr("pvtv", "終值現值", *v3(lambda s: f"={CC(s)}{VR['tv']}/(1+{W_})^({ST}+5)"), fmt="#,##0.0")
vr("ev", "企業價值 EV（原始讀數）", *v3(lambda s: f"={CC(s)}{VR['pvx']}+{CC(s)}{VR['pvtv']}"), fmt="#,##0.0")
vr("evu", "企業價值（下限 0；G9）", *v3(lambda s: f"=MAX(0,{CC(s)}{VR['ev']})"), fmt="#,##0.0", note="原則第 56 條：情境 EV ≤ 0 時以 0 計；本模型三情境原始讀數皆為正時與上列相同")
vr("tvsh", "終值占 EV", *v3(lambda s: f'=IF({CC(s)}{VR["ev"]}>0,{CC(s)}{VR["pvtv"]}/{CC(s)}{VR["ev"]},"N/M")'), fmt="0.0%", note="分母≤0 顯示 N/M")
vr("eq", "股權價值＝EV（下限 0）＋現金＋投資有價證券 − 租賃 − 借款 − 非控制權益 − 未付中間股利", *v3(lambda s: f"={CC(s)}{VR['evu']}+cash_0+sec_0-fin_lease-debt_0-mi_0-div_pay"), fmt="#,##0.0")
vr("ps0", "DCF 每股價值（評價日；÷現流通股）", *v3(lambda s: f"={CC(s)}{VR['eq']}*1000/sh_now"), fmt="#,##0")
vr("dcf", "DCF 目標價（推到目標時點、扣期間內除息股利）", *v3(lambda s: f"=MAX(0,{CC(s)}{VR['ps0']}*(1+{KE})^{YT}-(PL!{ref(s, 'dps', 2027)}-div_int)-PL!{ref(s, 'dps', 2028)}/2)"), fmt="#,##0", note="期間內除息：FY2027 期末股利（全年減中間 23）、FY2028 中間股利（以全年一半估）")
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
vr("cons", "市場共識目標價（18 家平均；S&P Global 經 stockanalysis，2026-11-20）", "=cons_tp", fmt="#,##0")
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
    return ("成立條件（Sens 反解）：翻為放空只要下列任一項：舊作目錄年增 gc_28 降到 " + (f"{k['gc_28']['down']*100:.1f}%" if k['gc_28'].get('down') is not None else "—") + "（基準 10%）、IP 定價權 pi 降到 " + (f"{k['pi']['down']*100:+.1f}%" if k['pi'].get('down') is not None else "—") + "／年（基準 0%）或日圓兌美元 fx 升值到 " + (f"{k['fx']['down']:.1f}" if k['fx'].get('down') is not None else "—") + "（基準 157）；相對倍數只用 PS 讀數加權 " + f"{ps:,.0f}" + "（" + _SJ["rel_ps_only|高"]["rec"] + "）、只用 PSG 讀數 " + f"{pg:,.0f}" + "（" + _SJ["rel_psg_only|低"]["rec"] + "）；基準依統一規則夾在本公司 20 季最低，再低一點就回到放空；重判觸發＝加權目標價達 −25% 邊界（現價×0.75）。")
COND = _cond()
# 並列結果：Comparable 對相對倍數為線性，換一個相對倍數只要按比例縮放；欄位＝加權目標價／上檔空間／評等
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
vr("stale", "同業倍數日期（逾期標示）", f'="P/S：七家同業皆 {PXDS}（逾期 {PPG["n_stale"]} 家，未逾期）；TTM 營收季末：任天堂 2026-09-30，Konami 推定 2026-09-30（疑偏高），Square Enix、Bandai Namco、Koei Tecmo 2026-06-30，Nexon 2026-06-30 附近；對照案資料庫季末 2026-09-30（僅 {PPG["db_last_quarter"]["n_peers"]} 家同業有點，逾期）"', fmt="@")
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
rv("sum", "摘要（公式組字）", f'="現價 "&TEXT(px,"#,##0")&" 日圓隱含 FY2028–FY2032 營業利益率約 "&TEXT(B{4 + 4},"0.0%")&"，模型情境 B 為 "&TEXT(B{4 + 5},"0.0%")&"（"&IF(B{4 + 4}>B{4 + 5},"現價要求高於模型","現價要求低於模型")&" "&TEXT(ABS(B{4 + 6}),"0.0")&" 個百分點）；FY2027 公司指引營業利益率 39.5%（Interested-party，不進模型）。"', "@")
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
rc("r27", "FY2027E 營收（¥B）vs 公司指引", f"={BPL('rev', 2027)}", fv("guid.rev27") / 1000, "=B{r}/C{r}-1", "指引 2026-05-13 發布、10-27 維持；FY2026 初始指引 190.0 對實績 195.4（高 2.8%）；模型不向指引收斂", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("o27", "FY2027E 營業利益（¥B）vs 公司指引", f"={BPL('oi', 2027)}", fv("guid.oi27") / 1000, "=B{r}/C{r}-1", "FY2026 初始指引 73.0 對實績 75.3（高 3.1%）", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("m27", "FY2027E 營業利益率 vs 公司指引 39.5%", f"={BPL('oi', 2027)}/{BPL('rev', 2027)}", fv("guid.oi27") / fv("guid.rev27"), "=(B{r}-C{r})*100", "差為百分點", fmts=[None, "0.0%", "0.0%", "0.0"])
rc("n27", "FY2027E 歸屬淨利（¥B）vs 公司指引", f"={BPL('ni', 2027)}", fv("guid.ni27") / 1000, "=B{r}/C{r}-1", "", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("h2r", "FY2027E 隱含下半期營收（¥B；模型全年減上半期實績 120.887）", f"={BPL('rev', 2027)}-h1_rev", "=h_rev26-h1_rev_py", "=B{r}/C{r}-1", "對照＝FY2026 下半期（全年減上半期）；差為年增率", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("h2o", "FY2027E 隱含下半期營業利益（¥B；模型全年減上半期實績 60.769）", f"={BPL('oi', 2027)}-h1_oi", f"=Hist!G{HR['oi']}-h1_oi_py", "=B{r}/C{r}-1", "對照＝FY2026 下半期；若模型隱含下半期營業利益遠低於去年同期，表示全年估值保守或上半期有一次性", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("h2m", "FY2027E 隱含下半期營業利益率", "=B{p}/B{q}", "=C{p}/C{q}", "=(B{r}-C{r})*100", "對照＝FY2026 下半期；差為百分點", fmts=[None, "0.0%", "0.0%", "0.0"])
rc("c27", "FY2027E 營收 vs 賣方共識 222.05（2026-10-02，上半期決算前，只作歷史對照）", f"={BPL('rev', 2027)}", fv("cons.rev27"), "=B{r}/C{r}-1", "S&P Global 經 stockanalysis；18 家；EPS 共識：未找到", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
rc("c28", "FY2028E 營收 vs 賣方共識 244.44（2026-10-02，財報前）", f"={BPL('rev', 2028)}", fv("cons.rev28"), "=B{r}/C{r}-1", "", fmts=[None, "#,##0.0", "#,##0.0", "0.0%"])
for k in ("r27", "o27", "m27", "n27", "h2r", "h2o", "h2m", "c27", "c28"):
    rr = RCR[k]
    for c in range(1, 5):
        v = RC.cell(rr, c).value
        if isinstance(v, str): RC.cell(rr, c).value = v.replace("{r}", str(rr)).replace("{p}", str(RCR["h2o"])).replace("{q}", str(RCR["h2r"]))
rch("2. 分部（官方四分部）：FY2027 上半期實績 vs 模型 FY2027E 隱含下半期", ["分部", "上半期實績（¥B）", "上半期年增", "模型 FY2027E", "隱含下半期（¥B）", "隱含下半期年增", "實績 FY2026", "FY2026 上半期實績（¥B）"])
h1fy = {"dc": ("Digital Contents", 0.708), "arc": ("Arcade Operations", 0.262), "ae": ("Amusement Equipments", 0.089), "oth": ("Other", -0.047)}
for k, z in SEGL:
    rr = rc("h1" + k, z, round(fv(f"seg.{z}.h127") / 1000, 3), h1fy[k][1], f"=PL!{ref('B', 'r_' + k, 2027)}", None, None, f"={HC('s_' + k, 2026)}", round(fv(f"seg.{z}.h126") / 1000, 3), fmts=[None, "#,##0.0", "0.0%", "#,##0.0", "#,##0.0", "0.0%", "#,##0.0", "#,##0.0"])
    RC.cell(rr, 8).font = BLUE
    RC.cell(rr, 5, f"=D{rr}-B{rr}").number_format = "#,##0.0"
    RC.cell(rr, 6, f"=E{rr}/(G{rr}-H{rr})-1").number_format = "0.0%"
rc("h1t", "合計", f"=SUM(B{RCR['h1dc']}:B{RCR['h1oth']})", None, f"=SUM(D{RCR['h1dc']}:D{RCR['h1oth']})", f"=SUM(E{RCR['h1dc']}:E{RCR['h1oth']})", None, f"=SUM(G{RCR['h1dc']}:G{RCR['h1oth']})", f"=SUM(H{RCR['h1dc']}:H{RCR['h1oth']})", fmts=[None, "#,##0.0", None, "#,##0.0", "#,##0.0", None, "#,##0.0", "#,##0.0"])
RC.cell(RCR["h1t"], 6, f"=E{RCR['h1t']}/(G{RCR['h1t']}-H{RCR['h1t']})-1").number_format = "0.0%"
rch("3. 命題單位經濟（Digital Contents；FY2026A、FY2027E、FY2030E；情境 A／B／C）", ["項目", "情境 A", "情境 B", "情境 C", "說明"])
rc("uut26", "FY2026A 銷售本數合計（百萬本）", f"={ref('B', 'ut', 2026) and 'PL!' + ref('B', 'ut', 2026)}", None, None, "Hist 頁實績", fmts=[None, "#,##0.00"])
rc("uut27", "FY2027E 銷售本數合計（百萬本；含上半期實績 36.86）", *["=PL!" + ref(s, "ut", 2027) for s in "ABC"], "三情境同值：AI 效應自 FY2028 起", fmts=[None, "#,##0.00", "#,##0.00", "#,##0.00"])
rc("uut30", "FY2030E 銷售本數合計（百萬本）", *["=PL!" + ref(s, "ut", 2030) for s in "ABC"], "目錄年增逐年衰減；C 情境另扣注意力分流", fmts=[None, "#,##0.00", "#,##0.00", "#,##0.00"])
rc("uasp30", "FY2030E 數位單價（日圓/本；FY2026A 2,287）", *["=PL!" + ref(s, "aspd", 2030) for s in "ABC"], "含匯率傳導與單價侵蝕", fmts=[None, "#,##0", "#,##0", "#,##0"])
rc("urd30", "FY2030E 開發投資額（¥B）", *["=PL!" + ref(s, "rd", 2030) for s in "ABC"], "人數 × 每人成本 × AI 節省", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("usav30", "FY2030E AI 開發成本節省（增量，¥B）", *["=PL!" + ref(s, "sav", 2030) for s in "ABC"], "", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("uero30", "FY2030E 單價侵蝕＋注意力分流損失營收（¥B）", *["=PL!" + ref(s, "ero", 2030) + "+PL!" + ref(s, "att", 2030) for s in "ABC"], "侵蝕", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("uinf30", "FY2030E 推論成本（¥B）", *["=PL!" + ref(s, "inf", 2030) for s in "ABC"], "開發工具；占營收約 0.01%，不重大", fmts=[None, "#,##0.0000", "#,##0.0000", "#,##0.0000"])
rc("uain30", "FY2030E AI 淨效果（營業利益，¥B）", *["=PL!" + ref(s, "ain", 2030) for s in "ABC"], "三情境分化：A＝節省大、侵蝕小；C 相反（模型輸出，非獨立證據）", fmts=[None, "#,##0.0", "#,##0.0", "#,##0.0"])
rc("uinfr", "FY2030E 推論成本占營收", *["=PL!" + ref(s, "inf", 2030) + "/PL!" + ref(s, "rev", 2030) for s in "ABC"], "推論成本占營收", fmts=[None, "0.0000%", "0.0000%", "0.0000%"])
rc("uwip", "FY2026A 在製週期（仕掛品 ÷ 開發投資額，年）／FY2030E", f"={HC('wip', 2026)}/{HC('rd', 2026)}", "=PL!" + ref("B", "wipy", 2030), "=PL!" + ref("C", "wipy", 2030), "情境 B／C 的 FY2030E 值（A 欄為 FY2026A 實績）", fmts=[None, "0.000", "0.000", "0.000"])
RC.cell(RCR["uut26"], 2).value = "=PL!" + ref("B", "ut", 2026)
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
    if key in ("cons_tp", "tp_wA", "tp_wB", "tp_wC", "sbc_ab") or key.startswith("scn_"): continue
    for side, v in (("低", lo), ("高", hi)):
        if isinstance(v, (int, float)) and isinstance(row_[4], (int, float, str)) and v != (base if isinstance(base, (int, float)) else None):
            cases.append((key, side, [(key, v)], item))
AIOFF = [(f"{k}_{L}", 0.0) for k in ("ai_dev", "ai_cyc", "aier", "ai_att") for L in "ABC"] + [("tpd", 0.0)]
EXTRA = [("combo_route", "低", [("ptok", TKI["IF_PriceFresh_Luna"]["values"] * 0 + blend("Luna")), ("tok_mult", tm[3])], "聯動：改走便宜模型（token 市價取低、每任務 token 取高）"),
         ("combo_pxcost", "高", [("ptok", blend("Sol")), ("tpd", 6000.0)], "聯動：token 市價高且用量高（價格與用量同向；推論成本仍不重大）"),
         ("peer_ps_db", "低", [("ps_med", PPG["db_last_quarter"]["median"])], "同業 P/S＝資料庫最近一季中位（對照，G7 第 2 條）"),
         ("rel_ps_only", "高", [("cm_adj", RM["ps_reading"])], "相對倍數只用 PS 讀數（ps_only）"),
         ("rel_psg_only", "低", [("cm_adj", RM["psg_reading"])], "相對倍數只用 PSG 讀數（psg_only）"),
         ("beta_peer_ref", "低", [("beta", round(0.67 * 0.33 + 0.33, 4))], "β 對照：同業中位 0.33 做 Blume 調整（0.551；同業中位不是本公司 β 來源，只作對照）"),
         ("combo_ai_off", "低", AIOFF, "AI 全關：無 AI 節省、在製週期不縮短、無侵蝕與注意力分流、無推論成本（對照）"),
         ("combo_cost_flat", "高", [("w", 0.07), ("gd", 0.06)], "聯動：開發人員年增與每人成本年增同取高（成本通膨且人力擴張；AI 節省不變）")]
cases += EXTRA
SE["A1"] = "Sens — 敏感度：一次改一個 In 頁輸入（敏感度低／高，整本以 LibreOffice 重算），讀加權目標價。token 市價高案只動成本一邊，標「上界」；聯動案另列。"
SE["A2"] = "豁免：cons_tp 不列：只作對照，不進模型，不影響任何目標價；dlt 不列：分配類參數，只拆新作與目錄隱含營收，不改 Digital Contents 合計與目標價；sbc_ab 不列：只用於 Val 對照列，不進加權目標價。"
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
SE.cell(rr, 1, "反解（整本重算；支持現價所需值與評等翻轉值；建置時由 sens_capcom.py 寫入）").font = BOLD; SE_K0 = rr; rr += 1
hdr(SE, rr, ["變數", "支持現價（目標價＝現價）所需值", "基準值", "評等升一級邊界（上檔空間 +25%，目標價＝1.25×現價）所需值", "評等降一級邊界（上檔空間 −25%，目標價＝0.75×現價）所需值"]); rr += 1
KR = SENS.get("kreq", {})
SE_KR = {}
for kk, lab in (("gc_28", "舊作目錄銷售本數年增（FY2028）"), ("pi", "IP 定價權：單價年變動（FY2028 起）"), ("fx", "日圓兌美元")):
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
rd("a1", f'"Capcom（9697）個股模型 {VER}｜build_id {BUILD_ID}｜資料截止日 "&TEXT(data_date,"yyyy-mm-dd")&"｜成品日 {VDATE}｜股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"｜目標時點 "&TEXT(tp_date,"yyyy-mm-dd")&"｜本版未做先驗"')
rd("sp", '""')
rd("thesis", '"命題：AI 進入遊戲開發後，Capcom 的價值取決於（1）開發成本下降（AI 工具節省開發投資、縮短在製週期）與（2）IP 定價權（銷售本數 × 平均售價，數位占比、折扣）能否蓋過 AI 生成內容增加供給造成的單價與注意力侵蝕；Capcom 公開表示不把生成式 AI 素材實裝於遊戲內容，AI 推論成本只在開發工具，不重大。"')
rd("rec", f'"投資建議："&{VB("rec")}&"（估值評等 "&{VB("vrate")}&"；收支合計 "&{T(VB("gate"), "#,##0.0")}&" 十億日圓，"&{VB("gatej")}&"）。條件式：在新作本數維持五年均值附近、舊作目錄年增逐年衰減、每本單價無趨勢、AI 節省依 Assumed 路徑的前提下成立；單價持續下滑或目錄成長中斷即失效。"')
for i, t in enumerate(("Digital Contents 營收＝銷售本數（新作＋舊作目錄）× 數位／實體單價；數位占比與匯率決定平均售價（自建命題，待 unit_economics 擴充）。",
                       "開發成本＝開發人員數 × 每人開發投資額 × (1 − AI 節省)；仕掛品＝開發投資額 × 在製週期；AI 淨效果＝開發成本節省 − 侵蝕損失 − 推論成本，三情境分化。",
                       "官方報告分部是 Digital Contents、Arcade Operations、Amusement Equipments、Other；新作、舊作目錄、手遊為 Digital Contents 的命題子列。",
                       "價值由 DCF 與 Comparable 各半，並看收支關卡；Comparable 用同業 P/S 中位 × 歷史相對倍數。"), 1):
    rd(f"p{i}", f'"{t}"')
rd("ans1", f'"Q：舊作目錄與 IP 定價權能撐住成長嗎？答：模型情境 B 下銷售本數 FY2026A "&{T(PBR("ut", 2026), "0.0")}&" 百萬本、FY2030E "&{T(PBR("ut", 2030), "0.0")}&" 百萬本，數位單價 FY2030E "&{T(PBR("aspd", 2030), "#,##0")}&" 日圓/本（FY2026A "&{T(PBR("aspd", 2026), "#,##0")}&"）；Digital Contents 營收 FY2030E "&{T(PBR("r_dc", 2030), "#,##0.0")}&" 十億日圓。模型輸出，非獨立證據。"')
rd("ans2", f'"Q：AI 淨效果多大？答：FY2030E 情境 A／B／C 的 AI 淨效果（營業利益）為 "&{T("PL!"+ref("A","ain",2030), "#,##0.0")}&"／"&{T("PL!"+ref("B","ain",2030), "#,##0.0")}&"／"&{T("PL!"+ref("C","ain",2030), "#,##0.0")}&" 十億日圓；推論成本僅 "&{T("PL!"+ref("B","inf",2030), "0.000")}&" 十億日圓（占營收 "&{T("PL!"+ref("B","inf",2030)+"/PL!"+ref("B","rev",2030), "0.000%")}&"），不重大。"')
rd("ans3", f'"Q：現價要求什麼？答："&RevDCF!B{RVR["sum"]}')
rd("o1", f'"1. 營收：FY2027E "&{T(PBR("rev", 2027), "#,##0.0")}&" 十億日圓（公司指引 210.0，上半期實績 120.9），FY2028E "&{T(PBR("rev", 2028), "#,##0.0")}&"，FY2030E "&{T(PBR("rev", 2030), "#,##0.0")}&"（以上為情境 B 模型輸出）。"')
rd("o2", f'"2. 利益率：FY2027E 營業利益 "&{T(PBR("oi", 2027), "#,##0.0")}&" 十億日圓（指引 83.0，上半期實績 60.8），營業利益率 "&{T(PBR("oi", 2027)+"/"+PBR("rev", 2027), "0.0%")}&"，FY2030E "&{T(PBR("oi", 2030)+"/"+PBR("rev", 2030), "0.0%")}&"。"')
rd("o3", f'"3. 估值：DCF "&{T(VB("tpdcf"))}&"、Comparable "&{T(VB("tpcomp"))}&"、加權 "&{T(VB("tp"))}&" 日圓；現價 "&{T(VB("px"))}&"（"&TEXT(px_date,"yyyy-mm-dd")&"）；DCF 與 Comparable 落差 "&{T(VB("gap"))}&" 日圓，時點與倍數可完全分解。"')
rd("o4", f'"4. 收支：FY2027–FY2031 自由現金流扣股利合計 "&{T(VB("gate"), "#,##0.0")}&" 十億日圓，關卡"&{VB("gatej")}&"；無借款，現金 "&{T("cash_0", "#,##0")}&" 十億日圓。"')
rd("o5", f'"5. 成本側：開發投資額 FY2026A "&{T(PBR("rd", 2026), "#,##0.0")}&" → FY2030E "&{T(PBR("rd", 2030), "#,##0.0")}&" 十億日圓（情境 B）；開發人員 FY2026 末 3,011 人。公司稱 AI 效率『需時間量化』，節省幅度為 Assumed。"')
rd("hero", f'"加權目標價 "&{T(VB("tp"))}&" 日圓，上檔空間 "&{T(VB("up"), "+0.0%;-0.0%")}&"（現價 "&{T(VB("px"))}&"，"&TEXT(px_date,"yyyy-mm-dd")&" 收盤）；DCF "&{T(VB("tpdcf"))}&"、Comparable "&{T(VB("tpcomp"))}&"。上半期實績強（營收 +49%、營業利益 +55%），但模型不向指引或上半期外推；結論最依賴相對倍數（取本公司 20 季最低 "&TEXT(cm_adj,"0.00")&"，現行 "&TEXT(ps_cp/ps_med,"0.00")&"）與舊作目錄成長。"')
rd("diag", f'"發布前合理性診斷（G3）：DCF 目標價 ÷ 現價 "&{T(VB("tpdcf")+"/"+VB("px"), "0.00")}&" 倍（"&IF(AND({VB("tpdcf")}/{VB("px")}>=0.25,{VB("tpdcf")}/{VB("px")}<=4),"在 0.25–4 倍內","超出 0.25–4 倍，須診斷")&"）；EV "&IF(Val!C{VR["ev"]}>0,"為正","為負")&"；評等 "&{VB("vrate")}&IF(OR({VB("vrate")}="強力買進",{VB("vrate")}="強力放空"),"，須診斷","，非強力評等")&"；FY2027E 營收較公司指引 "&TEXT({PBR("rev", 2027)}/{fv("guid.rev27") / 1000}-1,"+0.0%;-0.0%")&"、營業利益較指引 "&TEXT({PBR("oi", 2027)}/{fv("guid.oi27") / 1000}-1,"+0.0%;-0.0%")&"（門檻 10%："&IF(OR(ABS({PBR("rev", 2027)}/{fv("guid.rev27") / 1000}-1)>0.1,ABS({PBR("oi", 2027)}/{fv("guid.oi27") / 1000}-1)>0.1),"超出，須診斷","未超出")&"）。診斷結論：Comparable（P/S 主腿）"&{T(VB("tpcomp"))}&" 日圓，DCF "&{T(VB("tpdcf"))}&" 日圓，落差 "&{T(VB("gap"))}&" 日圓；Comparable P/S "&{T(VB("pm"), "0.00")}&" 倍（同業中位 "&TEXT(ps_med,"0.00")&" × rel_mult "&TEXT(cm_adj,"0.00")&"）、DCF 隱含 P/S "&{T(VB("mdcf"), "0.00")}&" 倍，WACC "&TEXT({VB("wacc")},"0.0%")&"（日圓名目 rf "&TEXT(rf,"0.00%")&" 加低 Beta "&TEXT(beta,"0.00")&"）；兩法落差主要來自倍數與折現率口徑，屬估值方法間的經濟判斷，非建模錯誤。"')
rd("dist", f'IF({VB("dist")}<5,"評等距最近邊界僅 "&{T(VB("dist"), "0.0")}&" 個百分點（加權目標價再 "&TEXT(IF({VB("up")}<0,0.75*{VB("px")},1.25*{VB("px")})-{VB("tp")},"+#,##0;-#,##0")&" 日圓即翻轉評等）。{COND}","評等距最近邊界 "&{T(VB("dist"), "0.0")}&" 個百分點。")')
rd("drv", f'"驅動：Digital Contents 營收＝(數位本數×數位單價＋實體本數×實體單價)＋手遊；本數＝新作＋舊作目錄，單價隨匯率傳導、IP 定價權與 AI 單價侵蝕；其他三分部＝上半期實績＋下半期估，之後年增；合計＝合併營收（核對列歷史差 1–2 百萬日圓為公司揭露值四捨五入）。成本＝開發人員×每人成本×AI 節省轉入（扣仕掛品增加）＋其他營業成本率×營收＋銷管費率×營收。"')
rd("ver", f'"{VER}（{VDATE}，全市場稽核修正）：相對倍數夾在本公司 20 季範圍內（取最低 "&TEXT(cm_adj,"0.00")&"，原 "&TEXT(rm_geo,"0.00")&"）；Comparable 不再扣非控制權益；預測不變。v0.2.1（2026-12-23）：投資有價證券改為 2026-09-30 推估值（15.053 ＋ 上半期購入 14.527 ＝ 29.580 十億日圓）、非控制權益改 0.010、股利支付日更正為 2026-11-16、rf 逾期天數改為隨日期計算、12 列情境輸入補區間；預測不變。前一版 v0.2（2026-12-03，G14 12 月全批更新）：(1) 現價、rf 改讀 data/tools/px.py（現價 {PXDS} 收盤 "&TEXT(px,"#,##0")&" 日圓，v0.1 為 2026-11-27 的 4,321；rf 日本 10 年期 "&TEXT(rf,"0.000%")&"，v0.1 為 2.704%）；(2) 同業 P/S 改讀 peer_ps_{PX.DATE}_capcom.json（七家皆 {PXDS} 價格日，中位 "&TEXT(ps_med,"0.00")&"，v0.1 為 4.80）；(3) 相對倍數沿用方法 v2（geo_base "&TEXT(rm_geo,"0.00")&"，與 v0.1 同）；(4) 終值折現年數已量測：與評價日到 FY2032 年底的年數相同（Val 頁 pvtv 列為評價日後第一欄長度＋5 年），不修改；(5) 截至 {PXDS} 無新季度實績（最近實績季仍為 FY2027 上半期＝2026-09-30；第 3 季要到 2026-12-31 才結束）；(6) 匯率 fx／fx_26 是公司半期平均假設，維持原定義不隨即期匯率更換。承前：評價日 2026-09-30、Beta 本公司兩來源 Blume 調整後取中位、DCF 評價日後第一欄用下半期模型損益、情境 EV 下限 0（G9）、DCF 股票薪酬加回對照列不進加權目標價。本版未做先驗；未做 Meta 的算力、自用 AI 讀法 2、Wattonomics、三層協調（不適用：非算力公司、非 Siliconomics 覆蓋）。"')
rd("rm1", f'"相對倍數與 Comparable 口徑（G6）：rel_mult＝"&TEXT(cm_adj,"0.00")&"（PS 與 PSG 兩讀數幾何平均為 "&TEXT(rm_geo,"0.00")&"，低於本公司 20 季最低 "&TEXT(rm_min,"0.00")&"，依統一規則夾到最低；來源 relmult_hist/out/capcom.json，Derived）。Comparable 主腿：同業 P/S 中位 "&TEXT(ps_med,"0.00")&"（七家，"&TEXT(px_date,"yyyy-mm-dd")&" 價格日；對照案資料庫季末中位 "&TEXT(ps_db,"0.00")&"）× rel_mult "&TEXT(cm_adj,"0.00")&" ＝ "&TEXT({VB("pm")},"0.00")&" 倍，乘目標時點 TTM 營收（FY2027E 與 FY2028E 依日數加權）後 ÷ 評價日基本流通股數。本公司現行 P/S "&TEXT(ps_cp,"0.00")&"，為同業中位的 "&TEXT(ps_cp/ps_med,"0.00")&" 倍。Sens 另列同業 P/S＝資料庫最近一季中位案、ps_only "&TEXT(rm_ps,"0.00")&"、psg_only "&TEXT(rm_psg,"0.00")&"、未夾住的 geo_base、20 季最高。盈餘型倍數（P/E、EV/EBIT）同業資料未取得，未作對照列。"')
rd("rm2", f'IF(rm_div>0.3,"PS 與 PSG 兩讀數差異大（分歧度 "&TEXT(rm_div,"0%")&"，超過 30%）：PS 讀數 "&TEXT(rm_ps,"0.00")&"、PSG 讀數 "&TEXT(rm_psg,"0.00")&"。原因是成長比：本公司 TTM 營收年增 "&TEXT(rm_gco,"0.0%")&"，同業中位 "&TEXT(rm_gpe,"0.0%")&"（relmult_hist 方法 v2：取同業有值達門檻的最近季 {RM["growth_ratio"]["quarter"]}，{RM["growth_ratio"]["n_peers"]} 家同業有值、門檻 {RM["growth_ratio"]["threshold"]}；v2 前取 2026-09-30、僅 3 家同業有值，成長比 0.88），成長比 "&TEXT(rm_gr,"0.00")&"；PSG 讀數＝PSG 相對值中位數 "&TEXT(rm_psgm,"0.00")&" × 成長比 "&TEXT(rm_gr,"0.00")&" ≈ "&TEXT(rm_psgm*rm_gr,"0.00")&"。PS 讀數不計成長差，PSG 相對值中位數 "&TEXT(rm_psgm,"0.00")&" 低於 1（歷史上本公司每單位成長的 P/S 低於同業），乘成長比後讀數低於 PS 讀數；PSG 有效點僅 12 季（門檻）。兩者幾何平均 "&TEXT(rm_geo,"0.00")&" 低於 PS 序列 20 季的最低 "&TEXT(rm_min,"0.00")&"，因此夾到最低。並列結果：只用 PS 讀數 "&TEXT(Val!B{VR["alt_ps"]},"#,##0")&" 日圓（"&Val!D{VR["alt_ps"]}&"）、不夾住 "&TEXT(Val!B{VR["alt_raw"]},"#,##0")&" 日圓（"&Val!D{VR["alt_raw"]}&"）、用現行相對值 "&TEXT(Val!B{VR["alt_cur"]},"#,##0")&" 日圓（"&Val!D{VR["alt_cur"]}&"）。","PS 與 PSG 兩讀數分歧度 "&TEXT(rm_div,"0%")&"，未超過 30%。")')
rd("sp2", '""')
rd("h_md", '"市場資料日期"', formula=True)
rd("md1", f'"現價 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤，經 px.py）；rf {PXR["date"]}（較現價日早 "&(NETWORKDAYS(DATE({PXR["date"][:4]},{int(PXR["date"][5:7])},{int(PXR["date"][8:])}),px_date)-1)&" 個營業日，"&IF(NETWORKDAYS(DATE({PXR["date"][:4]},{int(PXR["date"][5:7])},{int(PXR["date"][8:])}),px_date)-1>2,"逾期","未逾期")&"）；同業 P/S：七家皆 {PXDS}（逾期 {PPG["n_stale"]} 家），TTM 營收季末多為 2026-06-30（Konami 的 TTM 疑偏高，見 README 限制）；匯率為公司半期平均假設；共識目標價 2026-11-20（上半期決算後）、營收共識 2026-10-02（上半期決算前，只作歷史對照）。"')
rd("h_fail", '"主要失效條件"', formula=True)
rd("f1", '"每本平均單價趨勢轉為下降（觀察：每季數位銷售額 ÷ 數位銷售本數；FY2022–26 為 2,167／2,072／2,343／2,217／2,287 日圓，無趨勢）。"')
rd("f2", '"舊作目錄銷售本數年增掉到基準以下（觀察：Platinum Titles 累計本數與決算說明資料的目錄占比；FY2026 目錄占 83.7%）。"')
rd("f3", '"AI 效率沒有帶來開發投資額占營收下降，或開發人員成本年增高於假設（觀察：開發投資額、連結開發人員數、仕掛品；FY2026 開發投資額 54.8、人員 3,011）。"')
rd("h_risk", '"風險登錄"', formula=True)
RISK_HDR = rrd[0]
for t in (("風險", "是否建模", "理由", "觀察指標"),
          ("單一大作命中率（新作 FY2022–26 每年 8.6–12.4 百萬本）", "是（nb、h2n 區間）", "本數有五年區間，單作表現屬事件", "新作首月與累計銷售本數"),
          ("匯率（日圓兌美元；海外銷售本數占比約 90%）", "是（Sens：fx、fx_26）", "營收以日圓報、海外單價以外幣計", "公司半期平均匯率假設"),
          ("生成式 AI 供給與平台政策", "是（單價侵蝕、注意力分流）", "公司稱不實裝 AI 生成素材；外部供給增加無證據", "每本單價與目錄年增"),
          ("平台（Steam、Switch 2、PlayStation）條件", "否", "平台分成與主機週期無揭露", "主機出貨與平台政策公告"),
          ("控股結構（公司持有 114.7 百萬股庫藏，含員工持股信託）", "否", "庫藏股註銷或買回無預告", "公司適時開示")):
    r_ = rrd[0]; rrd[0] += 1
    for c, v in enumerate(t, 1): RD.cell(r_, c, v)
rd("sp3", '""')
rd("h_load", '"承重最大的 Assumed／Analogy 與可證偽指標"', formula=True)
rd("l1", '"舊作目錄銷售本數年增（gc_28，基準 10%，區間 4–18%）：FY2023–26 為 22%／24%／9%／25%；可證偽：Platinum Titles 目錄累計與下一季目錄本數。"')
rd("l2", '"IP 定價權（pi，基準 0%，區間 −4%～+3%）：五年數位單價無趨勢；可證偽：新作定價（US$69.99 級）與每本單價走勢。"')
_psonly = next(r_ for k_, sd_, r_, _ in SE_ROWS if k_ == "rel_ps_only")
rd("l3", f'"相對倍數 rel_mult（cm_adj，基準夾在 20 季最低，區間為未夾住值到 20 季最高）：兩讀數分歧大（成長比）；主腿為 P/S 口徑；可證偽：本公司現行 P/S 相對值（Val 頁 rel）持續高於或低於 rel_mult。這是本模型最脆弱的判斷（relmult_hist 方法 v2）：rel_mult 只用 PS 讀數時加權目標價（Sens）約 "&TEXT(Sens!D{_psonly},"#,##0")&" 日圓、評等 "&Sens!H{_psonly}&"（基準 "&TEXT(Val!B{VR["tp"]},"#,##0")&"）；PSG 有效點僅 12 季（門檻）；成長比取 {RM['growth_ratio']['quarter']}（{RM['growth_ratio']['n_peers']} 家同業有值，門檻 {RM['growth_ratio']['threshold']}），仍是單季讀數。"')
rd("l4", '"AI 效率（ai_dev，A／B／C 3%／1.5%／0.5%）與在製週期（ai_cyc）：公司稱效率『需時間量化』；可證偽：開發投資額占營收與仕掛品占開發投資額的逐年變化。"')
rd("sp4", '""')
rd("h_na", '"不適用說明"', formula=True)
rd("na1", '"不適用：Meta 的算力、Tokenomics 自用 AI 讀法 2、Wattonomics 對照：Capcom 不自建 AI 算力，AI 成本以向模型商購買的 token 計（開發工具）。"')
rd("na2", '"不適用：三層協調（Coord 頁、對帳中旗標、兩讀數）：非 Siliconomics 覆蓋。"')
rd("na3", '"股數：RSU 與選擇權庫藏股法：員工股份給付權利 0.388 十億日圓未見重大揭露，稀釋影響約 0.02%，以流通股數為準；ASR、可轉債：無。淨債務：只計借款（零）與融資租賃（5.1 十億日圓）；營業租賃不計。"')
rd("na4", '"本版未做先驗。"')
rd("unit", '"本次產業的單位經濟原型（遊戲）：營收恆等式＝銷售本數（新作＋舊作目錄）× 平均售價（數位比率、折扣）；AI 增量＝開發人員 × 每人成本 × AI 節省與在製週期縮短；AI 侵蝕＝AI 生成內容增加供給造成單價與注意力（目錄成長）下降；推論成本＝開發工具用量（遊戲內 AI 功能公司表示不實裝，不重大）。變數待 unit_economics 擴充；詳見 repo README。"')
rd("nf", '"未找到／未查：FY2022–FY2024 連結開發人員數與員工數；FY2026 全年 USD/JPY 平均；新作與舊作目錄各自營收；AI 營收、AI 專案成本與推論成本；股票薪酬；2026-09-30 投資有價證券期末餘額（以期初加購入推估）；EPS 共識；IR「Platinum Titles」頁本身（因網頁抓取額度用盡，改用說明資料的主要作品累計）；盈餘型同業倍數；2024-03-28 以前的股票分割紀錄。"')
rd("sp5", '""')
rd("h_ws", '"工作表：README、In、Hist、PL、CF、Val、Recon、RevDCF、Sens、Sources"', formula=True)
RD.column_dimensions["A"].width = 160; RD.column_dimensions["B"].width = 16; RD.column_dimensions["C"].width = 50; RD.column_dimensions["D"].width = 40
# ================= Sources =================
SO["A1"] = "Sources — 來源與版本"
SO["A2"] = "Tokenomics 快照"; SO["B2"] = f"{TKV}（{TK['source']['file']}；commit {TK['source']['commit'][:8]}；擷取 {TK['source']['extractedAt']}；names：data/tk_names.txt；重現檢查 import_tokenomics.py --check）"
SO["A3"] = "事實總帳"; SO["B3"] = f"data/facts_capcom.csv／json（{len(FJ)} 列）；研究包 data/research_capcom.md"
SO["A4"] = "公開資料局限"; SO["B4"] = "決算短信、決算說明資料、Integrated Report 經 WebFetch 摘要模型轉錄，PDF 原文未逐字人工核對；FY2027 上半期決算短信原檔於 2026-12-23 讀到，股數、現金、投資有價證券購入、非控制權益與股利支付日已對原檔；資料商只作第二來源。"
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
