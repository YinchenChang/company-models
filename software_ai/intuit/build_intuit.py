#!/usr/bin/env python3
"""Intuit 個股模型 v0.1（複製 SAP 樣板：記錄系統 × 代理取用費；加上消費者報稅與 Credit Karma 的雙向 AI 命題；命題＋營收分部 → 損益表 → FCFF DCF＋Comparable）。
用法：python3 build_intuit.py <raw.xlsx> [--sens data/sens_v01_20261207.json] [--kreq data/kreq_v01.json] [--rowmap rowmap.json] [--set key=value ...]
所有計算為活公式；輸入在 In 頁（藍字）。LibreOffice 重算後才有快取值。報表幣別 USD（百萬美元，除另註）。會計年度 7 月制（FY2027＝2026-08-01～2027-07-31）。
公開 repo：只含公司與市場事實，不含任何個人情境。本版未做事前驗證。
"""
import csv, datetime, hashlib, importlib.util, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

OUT = sys.argv[1]
SENS = sys.argv[sys.argv.index("--sens") + 1] if "--sens" in sys.argv else None
KREQ = sys.argv[sys.argv.index("--kreq") + 1] if "--kreq" in sys.argv else None
ROWMAP = sys.argv[sys.argv.index("--rowmap") + 1] if "--rowmap" in sys.argv else None
SETS = {}
for _i, _a in enumerate(sys.argv):
    if _a == "--set":
        _k, _v = sys.argv[_i + 1].split("=", 1)
        SETS[_k] = _v if "-" in _v[1:] else float(_v)
VER = "0.4"
VDATE = os.environ.get("VDATE", "20261229")
_HERE = os.path.dirname(os.path.abspath(__file__)); _SA = os.path.dirname(_HERE)
RHD = os.path.join(_SA, "data", "relmult_hist")
# G14：市場輸入一律在建置時讀共用資料檔（不寫死、不留副本）
_PXP = os.path.join(_SA, "data", "tools", "px.py")
_sp = importlib.util.spec_from_file_location("swai_px", _PXP); PX = importlib.util.module_from_spec(_sp); _sp.loader.exec_module(PX)
PXC, MP = PX.close("INTU"), PX.rf("US")
PXD = datetime.date.fromisoformat(PXC["date"]); RFD = datetime.date.fromisoformat(MP["date"])
if PXD >= datetime.date(2027, 7, 31): raise SystemExit("失敗：評價日 %s 已達或超過會計年度年底 2027-07-31；DCF 的 FY2027 剩餘期間公式（DATE(2027,7,31)）須改為下一個會計年度，請先改模型再建置。" % PXD)
PXS = PXD.isoformat(); PXF = "closes_%s.csv" % PX.DATE; PPF = "peer_ps_%s_intuit.json" % PX.DATE
PPJ = json.load(open(os.path.join(RHD, "out", PPF), encoding="utf-8"))
PP = PPJ["companies"]["intuit"]["groups"]["all"]
PPD = PPJ["as_of"]
_RMJ = json.load(open(os.path.join(RHD, "out", "intuit.json"), encoding="utf-8"))
_rts = importlib.util.spec_from_file_location("rel_target", os.path.join(_SA, "data", "tools", "rel_target.py")); _RT = importlib.util.module_from_spec(_rts); _rts.loader.exec_module(_RT)
RM = _RT.get("intuit", PX.DATE)      # 成長比兩邊都用目標日往前四季；係數夾在自身近 20 季範圍（規格第 5 節；2026-12-24，v0.3）
RM_METHOD = _RMJ["method_version"].split("（")[0]
PPCSV = list(csv.DictReader(open(os.path.join(RHD, "peer_ps.d", PX.DATE, "intuit.csv"), encoding="utf-8-sig")))
TKF = os.path.join(_HERE, "data", "tokenomics_snapshot_v22.6.json")
TK = json.load(open(TKF, encoding="utf-8"))
TKI = TK["items"]
_spf = importlib.util.spec_from_file_location("facts_intuit", os.path.join(_HERE, "facts_intuit.py")); FI = importlib.util.module_from_spec(_spf); _spf.loader.exec_module(FI)
QD = FI.QDATA
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
SHEETS = ["README", "In", "Q", "Q2Q4E", "Seg", "PL", "DCF", "Val", "RevDCF", "Recon", "Sens", "Sources"]
wb = openpyxl.Workbook()
SH = {n: wb.active if n == "README" else wb.create_sheet(n) for n in SHEETS}
SH["README"].title = "README"
nf = "未找到"


def tkv(name, i=None):
    v = TKI[name]["values"]
    return v if i is None else v[i]


def short(s):
    """工作簿內不放外部網址（HTML 不得含外部網址）：去掉來源字串中的 URL，保留括號內的文件名稱與申報編號。"""
    return re.sub(r"https?://[^\s（]+", "", s).strip()


# ---------------------------------------------------------------- In 頁
D0 = "Verified"; IP = "Interested-party"; AN = "Analogy"; AS = "Assumed"; DE = "Derived"
K10 = "Form 10-K FY2026（SEC 0000896878-26-000037，2026-09-09）"
Q1S = "Form 10-Q Q1 FY2027（SEC 0000896878-26-000045，2026-11-19）"
PR1 = "Q1 FY2027 新聞稿（8-K 附件 99.01，SEC 0000896878-26-000043，2026-11-19）"
TKS = f"Tokenomics {TK['source']['version']} 快照（data/tokenomics_snapshot_v22.6.json）"
INP = []


# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def add(key, label, unit, lo, base, hi, tag, src, inc=""):
    INP.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, inc), __file__, has_src2=False))


PXNOTE = PXC["note"]
add("px_date", "股價基準日（收盤）", "日期", None, PXD, None, D0, "software_ai/data/px/%s 代號 INTU（Yahoo Finance 日線收盤；經 data/tools/px.py 讀取）" % PXF)
add("px", "現價（%s 收盤）" % PXS, "US$/股", None, PXC["close"], None, D0, "software_ai/data/px/%s 代號 INTU；備註：%s" % (PXF, short(PXNOTE)))
add("sh_out", "流通股數（2026-11-12）", "M股", None, 264.015, None, D0, f"{Q1S} 封面：264,015 千股（2026-11-12）；Q1 FY2027 回購 4.6M 股（含 10 月底成交、11 月初交割 22 百萬美元）已反映在封面數")
add("rsu_vest", "未歸屬 RSU 與限制性股票（2026-10-31）", "M股", 11.0, 12.136, 12.136, D0, f"{Q1S} p.25 附註 10：12,136 千單位，為 RSU 與限制性股票未分列的總數；{K10} 只說高階主管有市場條件 RSU、未分列股數。公司未分列，基準全計（可能含市場條件 RSU，G12 第 1 條無法完全落實）；Sens 低端 11.0 為假設約 1.1M 屬市場條件而不計（Assumed）")
add("opt_n", "選擇權流通股數（2026-10-31）", "M股", None, 1.134, None, D0, f"{Q1S} p.25 附註 10：1,134 千股")
add("opt_k", "選擇權加權平均履約價", "US$/股", None, 558.75, None, D0, f"{Q1S} p.25 附註 10：558.75 美元；現價下為價外，庫藏股法無稀釋")
add("cash", "現金及約當現金（2026-10-31；4,042 扣除質押 350）", "US$ M", None, 3692, None, D0, f"{Q1S} p.5 資產負債表；不含 Funds receivable and amounts held for customers（客戶資金，DCF 規格第 3a 節不計）；已扣除特殊目的公司質押現金 350（附註 6：只能用來清償這些公司的債務；對應的 970 擔保循環信貸也不列債務）")
add("inv_st", "短期投資（公司自有；2026-10-31）", "US$ M", None, 1279, None, D0, f"{Q1S} p.5 資產負債表（Investments）")
add("inv_lt", "長期投資（2026-10-31）", "US$ M", None, 371, None, D0, f"{Q1S} p.5 資產負債表（Long-term investments；含非營業權益與債權投資）")
add("inv_lt_hc", "長期投資計入淨現金的比例", "比例", 0.0, 1.0, 1.0, AS, "DCF 規格第 3a 節：非營業權益投資計入；371 全為非上市權益投資：私募合夥權益 306（淨資產價值）與其他 65（10-Q 附註 2）；基準全計，低端不計")
add("debt_n", "優先無擔保票據本金（2026-10-31）", "US$ M", None, 6000, None, D0, f"{Q1S} p.20 附註 6（7 檔票據本金合計 6,000；帳面淨值扣未攤銷折價與發行成本後約 5,952）")
add("debt_s", "擔保循環信貸本金（非追索；資助小企業貸款；2026-10-31）", "US$ M", None, 970, None, D0, f"{Q1S} p.20–21 附註 6：SPV 的負債，只能以 SPV 資產清償；對應 Notes receivable held for investment 1,566＋held for sale 92（資產負債表 p.5）")
add("sec_in", "擔保循環信貸是否計入債務（0＝不計；1＝計入）", "0／1", None, 0, 1, AS, "基準不計：此負債非追索、由特殊目的公司持有的應收票據 780 與質押現金 350 對應（本模型兩項都不計入資產）；計入案沒有加回這 350，是下界；Sens 另列計入案")
add("lease", "營業租賃負債合計（2026-10-31）", "US$ M", None, 789, None, D0, f"{Q1S} p.22 附註 8：流動 103＋非流動 686")
add("lease_in", "營業租賃負債是否計入債務（1＝計入全額；0＝不計）", "0／1", 0, 1, 1, AS, "DCF 規格第 3a 節預設：全額計入。注意（規格第 3a 節未決事項）：營業租賃費用已在 EBIT 內扣除，又列為債務，同一義務扣兩次；Sens 低端為不計")
add("nci_bs", "非控制權益（2026-10-31）", "US$ M", None, 0, None, D0, f"{Q1S} p.5 資產負債表無非控制權益科目")
add("dps_run", "每股股利現行年化（US$/股；宣告季股利 1.38×4）", "US$/股", None, 5.52, None, D0, f"{PR1}：季股利 1.38 美元（2027-01-15 發放）；僅用於 Sens 案與收支關卡")
add("dps_sw", "目標價扣除的股利口徑（0＝最近一次已發放年度股利總額÷評價股數，規格第 3a 節；1＝現行年化 5.52）", "0／1", None, 0, 1, AS, "DCF 規格 v1.1.3：dps_tgt 取最近一次已發放年度現金股利總額（FY2026 現金流量表 1,347）÷評價用股數；Sens 高端改用現行年化")
add("rf", "無風險利率（美國 10 年期公債）", "比例", MP["value"] - 0.004, MP["value"], MP["value"] + 0.004, MP["tag"], "software_ai/data/market_params_%s.json（px.rf(\"US\")；全批統一，G14）：%s；%s；低／高 ±0.4 點為本模型區間" % (PX.DATE, short(MP["source"]), short(MP["note"])))
add("rf_date", "無風險利率資料日期", "日期", None, RFD, None, MP["tag"], "software_ai/data/market_params_%s.json US.date" % PX.DATE)
add("data_date", "資料截止日（市場輸入）", "日期", None, PXD, None, D0, "市場輸入截止日（現價、rf、同業 P／S）；財報最新季為 Q1 FY2027（截至 2026-10-31，2026-11-19 公布；研究包 2026-12-07 擷取，查 SEC 申報清單至 2026-11-25 無更新申報）")
add("build_date", "成品日", "日期", None, datetime.date(2026, 12, 29), None, D0, "本版建置日")
add("beta_raw", "Beta（5 年；兩個讀數 0.98 與 1.01 平均）", "—", 0.85, 0.995, 1.15, DE, "StockAnalysis INTU 統計頁 0.98（頁面更新 2026-12-06）與 Yahoo Finance 統計頁 1.01（WebFetch 快取 2026-10-21，較舊）；兩者為不同資料商，但 Yahoo 讀數偏舊；Blume 規格要求兩來源取中位（兩值取平均）")
add("erp", "股權風險溢酬", "比例", 0.04, 0.05, 0.06, AS, "DCF 標準規格預設 5%（4–6%）")
add("kd_sp", "稅前負債信用利差（相對 rf）", "比例", 0.003, 0.008, 0.015, AS, "優先票據信用評等與有效利率未取得（未找到；票面利率 1.35%–5.5%，p.20 附註 6，與市場利率無直接關係）；負債權重約 8%，影響小")
add("g_tv", "永續成長率", "比例", 0.02, 0.03, 0.04, AS, "DCF 標準規格預設 3%（2–4%）")
add("ronic_sp", "RONIC 減 WACC 的利差", "比例", -0.02, 0.0, 0.02, AS, "DCF 標準規格預設 RONIC＝WACC")
add("wacc_adj", "WACC 加減（百分點；DCF 規格第 4 節 WACC ±1pt 案）", "比例", -0.01, 0.0, 0.01, AS, "DCF 規格第 4 節要求敏感度涵蓋 WACC ±1pt；基準 0（WACC 由 CAPM 推出）")
add("tv_alt", "終值改用 FCFF×(1＋g)（0＝NOPAT 型；1＝替代法）", "0／1", None, 0, 1, AS, "DCF 規格第 4 節替代終值法；本模型無延伸期，故替代法有鑑別力")
add("gap_sw", "11-01 至評價日的現金流是否計入（0＝不計；1＝Q2–Q4 全計，從評價日起算）", "0／1", None, 0, 1, AS, "基準：淨現金取 2026-10-31 資產負債表、FY2027 的 Q2–Q4 現金流只計評價日之後，11-01 至評價日（約 34 天）的現金流兩邊都沒算；Sens 高端把整個 Q2–Q4 全計（該段現金流不折現，視為評價日已收到）")
add("mc_sale", "Mailchimp 出售量化案（0＝不建模；1＝依簽約條件扣除分部貢獻、加對價）", "0／1", None, 0, 1, AS, "2026-11-19 與 Bending Spoons 簽約、未交割；基準不建模（與先例一致），Sens 高端量化：DCF 扣 Mailchimp 稅後分部貢獻（交割日起）、Comparable 扣 Mailchimp 營收×套用倍數，兩邊都加對價")
add("mc_cash", "Mailchimp 出售對價：現金", "US$ M", None, 3310, None, D0, f"{Q1S} 附註 14（期後事項）：現金對價約 33.1 億美元，總對價約 36.8 億美元、受慣例交割調整；預計 2027 日曆年初交割、需監管核准（原文已用 WebFetch 讀取確認）")
add("mc_stock", "Mailchimp 出售對價：買方股票", "US$ M", None, 368, None, D0, f"{Q1S} 附註 14（期後事項）：約 3.68 億美元的 Bending Spoons 普通股，股數於簽約時固定、交割日公允價值可能不同，6 個月契約出售限制（禁售）；模型以簽約日面額計、未折價（禁售與買方為未上市公司的流動性折價未量化）。對價稅負方向未查清（Mailchimp 稅基未查；若購入成本高於對價則為資本損失，不計稅偏保守）")
add("mc_close", "Mailchimp 出售預計交割日", "日期", None, datetime.date(2027, 2, 1), None, AS, "公司稱預計 2027 日曆年初交割、需監管核准；取 2027-02-01 為假設")
add("mc_marg", "Mailchimp 分部營業利益率（近四季；稅前，未含平台層共用成本）", "比例", None, (604 - 139 + 202) / (1272 - 317 + 313), None, DE, "分部營業利益近四季＝FY2026 604 − Q1 FY2026 139 + Q1 FY2027 202（Q 頁 seg_mc_oi）÷ 同期 Mailchimp 營收 1,268；FY2026 全年 47.5%、Q1 FY2027 64.5%")
add("rel_ps_low", "相對倍數：PS 歷史相對值 20 季最低（只作對照）", "倍", None, RM["sens"]["ps_low"], None, DE, "relmult_hist JSON sens.ps_low（＝ps_stats.min，窗口 %d 季）" % RM["valid_points"]["window_quarters"])
add("tax", "稅率（用於 NOPAT 與稅前利益）", "比例", 0.22, 0.24, 0.26, D0, f"{K10} p.45：FY2026 有效稅率約 24%（1,451÷6,017＝24.1%）；{Q1S} p.23：Q1 FY2027 排除離散項目後約 24%，含離散項目 28%；公司長期 non-GAAP 稅率 24%（Interested-party，只作對照）")
add("w_dcf", "DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, AS, "原則第 4 節預設 50／50")
# 相對倍數（基準與低高）不得超出自身近 20 季範圍（2026-12-24）
_PSMIN, _PSMAX = RM["ps_stats"]["min"], RM["ps_stats"]["max"]
_RMB = min(max(RM["geo_base"], _PSMIN), _PSMAX); _RLO = max(RM["sens"]["low"], _PSMIN); _RLO = None if _RLO >= _RMB - 1e-9 else _RLO; _RHI = min(RM["sens"]["high"], _PSMAX)
add("cm_adj", "相對倍數 rel_mult（本公司 ÷ 同業中位數；乘在同業中位 P／S 上）", "倍", _RLO, _RMB, _RHI, DE,
    "software_ai/data/tools/rel_target.py 讀共用歷史庫（方法 %s，產生日 %s；規格 docs/plan/歷史相對倍數_PS與PSG.md 第 4、5 節）：%s；PS 讀數 %.3f、PSG 讀數 %.3f；基準與低／高都限制在自身近 20 季相對 P/S 的最低與最高之間；窗口 %d 季；同業 SAP、CRM、NOW、ADBE、WDAY、ADSK（6 家）；成長比兩邊都用目標日往前四季營收年增（同業門檻 ≥%d 家；截至 %s，%d 家）" % (RM_METHOD, _RMJ["generated"], RM["base_source"], RM["ps_reading"], RM["psg_reading"], RM["valid_points"]["window_quarters"], RM["growth_ratio"]["threshold"], RM["growth_ratio"]["quarter"], RM["growth_ratio"]["n_peers"]))
add("ps_peer", "同業中位 P／S（%s 為目標；Comparable 主腿）" % PXS, "倍", None, PP["peer_median_ps"], None, DE, "software_ai/data/relmult_hist/out/%s（價格＝%s 收盤；市值÷最新 TTM 營收；同業 %d 家中位數；價格日非 %s 者：%s）" % (PPF, PXF, PP["n_peers"], PXS, "、".join(PP["stale"]) or "無"))
add("ps_peer_date", "同業 P／S 價格日（目標日；個別同業逾期見說明）", "日期", None, datetime.date.fromisoformat(PPD), None, DE, "%s as_of；逾期同業 %s" % (PPF, "、".join(PP["stale"]) or "無"))
add("ps_peer_db", "同業中位 P／S：資料庫最近一季中位（對照；Sens 用）", "倍", None, PP["db_last_quarter"]["median"], None, DE, "%s db_last_quarter（季末 %s，%d 家）；相對現價日逾期" % (PPF, PP["db_last_quarter"]["q"], PP["db_last_quarter"]["n_peers"]))
add("rel_ps", "相對倍數：僅 PS 讀數（ps_only；Sens 用）", "倍", None, RM["sens"]["ps_only"], None, DE, "relmult_hist JSON sens.ps_only")
add("rel_psg", "相對倍數：僅 PSG 讀數（psg_only；Sens 用）", "倍", None, RM["sens"]["psg_only"], None, DE, "relmult_hist JSON sens.psg_only")
add("rel_div", "相對倍數：PS 與 PSG 兩讀數分歧度（divergence）", "比例", None, RM["divergence"], None, DE, "relmult_hist JSON divergence；divergence_gt_30pct＝" + str(RM["divergence_gt_30pct"]))
add("rel_gr", "相對倍數：成長比（目標日往前四季營收年增：本公司 ÷ 同業中位）", "比例", None, RM["growth_ratio"]["value"], None, DE, "relmult_hist/target_growth 檔（本庫各公司模型基準情境；方法 %s；往前四季截至 %s；本公司 %.1f%%、同業中位 %.1f%%（%d 家，門檻 %d））" % (RM["growth_ratio"]["method"], RM["growth_ratio"]["quarter"], RM["growth_ratio"]["company_g"] * 100, RM["growth_ratio"]["peer_median_g"] * 100, RM["growth_ratio"]["n_peers"], RM["growth_ratio"]["threshold"]))
# Q2–Q4 FY2027 各營收線年增（對 Q2–Q4 FY2026 實績；趨勢、不含新增代理計價）
GQ = [("qbo", "QuickBooks Online Accounting", 0.12, 0.16, 0.19, "Q1 FY2027 年增 18.9%（1,434÷1,206）、FY2026 +22.6%、FY2025 +21.9%（Derived）；逐季減速，Q2–Q4 取 16%（區間 12–19%）；公司指引只作對照（Interested-party）"),
      ("osv", "Online Services（不含 Mailchimp）", 0.13, 0.17, 0.21, "Q1 FY2027 年增 20.7%（999÷828）、FY2026 +24.2%（3,595÷2,895）；逐季減速"),
      ("dsk", "Desktop Ecosystem（QuickBooks Desktop Accounting＋Desktop Services and Supplies）", 0.0, 0.02, 0.04, "Q1 FY2027 年增 2.5%（650÷640）、FY2026 +6.1%（2,946÷2,775）；Desktop Accounting 含價格調整，Q2–Q4 取 2%"),
      ("mc", "Mailchimp", -0.04, -0.01, 0.01, "Q1 FY2027 年增 −1.3%（313÷317）、FY2026 −1.2%（1,272÷1,287）"),
      ("tt", "TurboTax（含 Live）", -0.02, 0.02, 0.05, "FY2026 +7.4%（5,296÷4,933）但美國聯邦申報件數 −2%（39.0M 對 39.9M）、營收成長靠 TurboTax Live（占 53%）組合與價格；Q1 FY2027 僅 +0.5%（季節性小）；Q2–Q4 取 2%，判斷題；承重 Assumed"),
      ("ck", "Credit Karma", 0.0, 0.04, 0.09, "Q1 FY2027 年增 8.8%（708÷651）但信用卡垂直 −16、公司將 FY2027 指引由 +11–13% 下修為 +3–7%（10-Q 稱較高利率與消費者行為轉變；Interested-party）；Q2–Q4 取 4%；承重 Assumed"),
      ("pt", "ProTax", -0.02, 0.01, 0.04, "Q1 FY2027 年增 13.3%、FY2026 +4.2%；Q1 占全年 7% 以下，Q2–Q4 取 1%")]
for k, lab, lo, b, hi, why in GQ:
    add("g_q_" + k, f"Q2–Q4 FY2027 {lab} 營收年增（對 Q2–Q4 FY2026）", "比例", lo, b, hi, AS, why + "；稅季集中於 Q3（FY2026 Q3 占全年 40%），Q2–Q4 合併處理，不拆季")
add("cs_d27", "Q2–Q4 FY2027 Cost of service 占營收比相對去年同期的變動", "百分點", 0.0, 0.008, 0.016, AS, "Q1 FY2027 為 +1.6 點（22.8% 對 21.2%；10-Q 稱雲端與 AI 相關成本增加）；Q2–Q4 取一半＝+0.8 點（區間 0 至 +1.6）；FY2026 Q2–Q4 為 18.2%")
add("eta27", "Q2–Q4 FY2027 營業費用成長對營收成長的彈性", "比例", -0.2, 0.2, 0.75, AS, "Q1 FY2027 營業費用 −1.8%（2,304 對 2,347）對營收 +12.1%，彈性約 −0.15（2026 年 5 月重組後人力下降）；Q2–Q4 取 0.2，區間含歷史 0.7–0.8")
add("opx_eta", "營業費用成長對營收成長的彈性（FY2028 起）", "比例", 0.6, 0.8, 1.0, DE, "歷史實績（Derived）：FY2025 營業費用 +12.7%（9,564 對 8,484）對營收 +15.6% 為 0.81；FY2026 +10.1%（10,533 對 9,564）對營收 +13.9% 為 0.73、FY2024（FY2023 營收未取得，未算）；規模經濟有歷史證據，但近兩年彈性接近 0.7–0.8；基準 0.8、低端 0.6、高端 1.0＝費用率持平（Sens 另列 η＝1.0 案）；G3 第 1 條")
add("restr27", "Q2–Q4 FY2027 重組費用（2026 計畫剩餘）", "US$ M", None, 11, None, D0, f"{Q1S} p.29 附註 13：計畫總成本 315、累計已認列 304，剩餘 11（Derived）")
add("am27r", "取得無形資產攤銷：Q2–Q4 FY2027（10-Q 預計表）", "US$ M", None, 475, None, D0, f"{Q1S} p.19 附註 5：FY2027 餘額 475")
add("am28", "取得無形資產攤銷：FY2028", "US$ M", None, 621, None, D0, f"{Q1S} p.19 附註 5")
add("am29", "取得無形資產攤銷：FY2029", "US$ M", None, 601, None, D0, f"{Q1S} p.19 附註 5")
add("am30", "取得無形資產攤銷：FY2030", "US$ M", None, 598, None, D0, f"{Q1S} p.19 附註 5")
add("am31", "取得無形資產攤銷：FY2031", "US$ M", None, 514, None, D0, f"{Q1S} p.19 附註 5")
add("am32", "取得無形資產攤銷：FY2032", "US$ M", 380, 420, 460, AS, f"{Q1S} p.19 附註 5：FY2032 以後合計 1,708，逐年未揭露（未找到）；FY2032、FY2033 為假設，遞減（514→420→380），剩餘約 908 在 FY2034 以後；不含未來併購")
add("am33", "取得無形資產攤銷：FY2033", "US$ M", 340, 380, 420, AS, "同上")
add("sbc_q", "Q2–Q4 FY2027 每季股票薪酬", "US$ M", 470, 495, 520, AS, f"Q1 FY2027 實績 495（{Q1S} p.6）、FY2026 Q2–Q4 平均 504（(2,056−543)÷3，Derived）；公司 FY2027 指引約 2,020（Interested-party，只作對照）")
add("sbc_pct", "股票薪酬占營收（FY2028 起；DCF 不加回，只用於加回對照與收支關卡）", "比例", 0.075, 0.085, 0.096, DE, f"實績（Derived）：FY2024 11.9%（1,940÷16,285）、FY2025 10.5%、FY2026 9.6%、Q1 FY2027 11.4%；FY2027E 約 8.5%；基準 8.5%，高端 9.6%＝FY2026 持平；G13 門檻 15% 不適用（量測見 Val 與 README）")
add("dep_pct", "折舊占營收（FY2028 起；FY2027 Q2–Q4 同）", "比例", 0.008, 0.009, 0.011, DE, "FY2026 折舊 187÷21,448＝0.87%、Q1 FY2027 1.08%（Derived）")
add("capex_pct", "資本支出占營收（購置不動產設備＋內部使用軟體）", "比例", 0.008, 0.011, 0.016, DE, "FY2024 1.5%、FY2025 0.7%、FY2026 1.0%，三年平均 1.07%（Derived）；基準取 1.1%；FY2027 公司指引約 255（占營收約 1.1%，Interested-party，只作對照）；Q1 季報現金流量表只列 P&E 購置 75")
add("wc_k", "營運資金增加（流出）占營收增量比例", "比例", 0.0, 0.05, 0.12, DE, "現金流量表營運資產與負債變動合計（負值＝流出）：FY2025 −206（營收增量 2,546，8.1%）、FY2026 −4（營收增量 2,617，0.2%）；FY2024 營收增量未取得；季節性大（Q1 FY2026 −636、Q1 FY2027 −349，稅季回補）；基準 5%，判斷題")
add("cs_dr", "Cost of service 占營收比逐年變動（FY2028 起）", "百分點/年", -0.005, 0.0, 0.005, AS, "基準＝FY2027E 持平（原則第 35 條）；Intuit Assist 與雲端成本上升對毛利的壓力以 FY2027 的 +0.8 點與 Seg 頁推論成本列捕捉，不再逐年加碼")
add("oth_run_n", "FY2028 起每年業外與財務淨額（利息費用 − 利息與其他收入，不含長期投資損益）", "US$ M", -200, -90, 0, AS, "Q1 FY2027 利息費用 72、利息與其他收入 170（含長期投資損益 119）→ 不含損益約 +51；淨額約 −21／季（Derived）；只影響稅前利益與 EPS，不進 FCFF；損益未預測")
add("sh27", "FY2027 加權稀釋股數（僅 EPS 顯示）", "M股", 263, 265, 267, DE, f"Q1 FY2027 稀釋 268（{Q1S}）、封面流通 264.0；公司 FY2027 指引約 264（Interested-party，只作對照）")
add("bb", "FY2028 起每年稀釋股數淨減少（僅 EPS 顯示）", "比例/年", 0.015, 0.03, 0.04, AS, "FY2026 稀釋 277 對 FY2025 283 為 −2.1%、Q1 FY2027 268 對 Q1 FY2026 281 為 −4.6%；回購授權餘額 6,400（Q1 FY2027 附註 10）")
add("gc_dec", "線上產品（QBO、Online Services）成長逐年衰減係數（FY2028 起，年增＝前一年年增 × 係數）", "倍", 0.80, 0.86, 0.92, AS, "無直接證據；QBO 年增 FY2025 21.9%→FY2026 22.6%→Q1 FY2027 18.9%（Derived）；承重 Assumed")
add("g_tt", "TurboTax 對照路徑年增（FY2028 起；無 AI 替代）", "比例", 0.01, 0.03, 0.05, AS, "FY2025 +9.4%、FY2026 +7.4%（美國聯邦件數 −2%，成長來自 TurboTax Live 組合與價格）；FY2027E 約 +2%；長期取 3%，判斷題")
add("g_ck", "Credit Karma 對照路徑年增（FY2028 起；無 AI 替代）", "比例", 0.03, 0.06, 0.10, AS, "FY2025 +33.7%、FY2026 +20.0%、Q1 FY2027 +8.8%、公司 FY2027 指引 +3–7%（Interested-party）；長期取 6%，判斷題")
add("g_pt", "ProTax 年增（FY2028 起）", "比例", 0.0, 0.02, 0.04, AS, "FY2025 +3.7%、FY2026 +4.2%")
add("g_dsk", "Desktop Ecosystem 年增（FY2028 起）", "比例/年", -0.04, -0.02, 0.0, AS, "公司逐步轉向線上；Desktop 近年仍成長（FY2026 +6.1%），長期遞減為假設")
add("g_mc", "Mailchimp 年增（FY2028 起；未計 2026-11-19 簽約之出售，交割後須重估）", "比例/年", -0.06, -0.02, 0.02, AS, "FY2026 −1.2%、Q1 FY2027 −1.3%；出售未交割，不建模（方向見 README）")
add("ex_tt", "TurboTax 營收中被通用模型取代自助報稅的風險比例（自助型占比）", "比例", 0.30, 0.47, 0.60, AS, "TurboTax Live（專家協助）占 TurboTax 營收 53%（FY2026，Interested-party）→ 自助型約 47%；是否全屬風險基數為假設，區間 30–60%")
add("ex_ck", "Credit Karma 營收中被通用模型或代理繞過轉介（比價、推薦）的風險比例", "比例", 0.25, 0.40, 0.60, AS, "公司未揭露各垂直轉介依賴度（未找到）；個人貸款、信用卡、保險三垂直皆為轉介付費；區間為假設")
add("ag27", "FY2027 代理取用費增量營收（Intuit Assist／AI 代理計價；Q2–Q4；趨勢成長之外的增量）", "US$ M", 40, 100, 300, AS, "公司未揭露 AI 營收、代理任務數或單價（未找到；10-K、10-Q、新聞稿、Fact Sheet 皆未列）；趨勢成長以未含新計價的口徑校準，增量另加；承重 Assumed 之一", "公司自揭 AI 產品名（Intuit Assist、Intuit Intelligence），無營收")
add("p0", "每個代理任務實現單價（FY2027）", "US$/任務", 0.02, 0.05, 0.10, AN, "Intuit 未揭露每任務價格；類比 Salesforce Agentforce 每動作 0.10 美元（Flex Credits，research_salesforce.md）作上緣、SAP 每動作 0.02 AI Units 作下緣；實現價格為假設；承重 Analogy")
add("gt_dec", "任務量成長逐年衰減係數", "倍", 0.5, 0.75, 0.9, AS, "無證據；判斷題")
add("tok_fresh", "Tokenomics IF_TaskTokFresh（任務 1＝一般聊天基準，向量第 1 欄）", "tok", None, tkv("IF_TaskTokFresh", 0), None, AN, TKS + "；公司未揭露每任務 token（未找到），以 Tokenomics 工作負載為類比，不標 Verified")
add("tok_cache", "Tokenomics IF_TaskTokCached（向量第 1 欄）", "tok", None, tkv("IF_TaskTokCached", 0), None, AN, TKS)
add("tok_dec", "Tokenomics IF_TaskTokDec（向量第 1 欄）", "tok", None, tkv("IF_TaskTokDec", 0), None, AN, TKS)
add("ctx_m", "每個計價任務相對基準聊天的 token 倍數（上下文、多步驟）", "x", 1, 3, 10, AS, "Intuit Assist 代理做記帳、對帳、報稅等多步驟任務，上下文含帳務資料；無揭露；承重 Assumed")
for nm, lab in (("L", "Luna"), ("T", "Terra"), ("S", "Sol")):
    for k, kk, lb in (("f", "Fresh", "新鮮輸入"), ("c", "Cached", "快取輸入"), ("o", "Out", "輸出")):
        add(f"tkp_{k}{nm}", f"{lab} {lb}價（US$／百萬 token）", "US$/M", None, tkv(f"IF_Price{kk}_{lab}"), None, DE, TKS + "；市場價，不自行重估")
add("mix_L", "模型組合：Luna 占比", "比例", None, 0.2, None, AN, "選哪一層價格屬類比（工作單 G2.1）；Intuit 不揭露所用模型")
add("mix_T", "模型組合：Terra 占比", "比例", None, 0.6, None, AN, "同上")
add("mix_S", "模型組合：Sol 占比", "比例", None, 0.2, None, AN, "同上")
add("route", "路由到便宜模型（0＝基準組合；1＝全部走 Luna）", "0／1", 0, 0, 1, AS, "工作單 G2.2：模型組合案例；只用於敏感度")
add("tk_pscale", "token 價格倍數（基準 1；只動成本一邊）", "x", 0.5, 1.0, 2.0, AS, "Tokenomics 價格不確定度；高案為上界（只動成本、售價不連動；聯動案另列）")
add("link_pass", "token 價格是否同步傳導到每任務售價（0＝否；1＝是）", "0／1", None, 0, 1, AS, "工作單 G2.2：價格與成本聯動案例；只用於敏感度")
add("pd_tok", "token 價格逐年變動（FY2028 起；待 AI供應鏈 登錄）", "比例/年", -0.25, 0.0, 0.0, AS, "Tokenomics 無年降幅登錄；基準 0（不降價，保守）；低端每年降 25%")
SC = {  # 情境專屬列（A 樂觀／B 基準／C 保守）
    "rho_tt": ("通用模型取代自助型 TurboTax 的年縮減率（FY2028 起）", "比例/年", 0.02, 0.06, 0.15, AS, "無揭露；公司風險因素稱通用型 AI 供應商可能降低進入障礙、第三方可能以降低客戶需求的方式部署 AI（10-K Item 1A，Verified 文字、無量化）；三情境以縮減率分化為假設", ""),
    "rho_ck": ("通用模型或代理繞過 Credit Karma 轉介的年縮減率（FY2028 起）", "比例/年", 0.01, 0.04, 0.10, AS, "無揭露；機制：代理直接比價並向用戶推薦金融產品，繞過比價平台；三情境為假設", ""),
    "gt0": ("每任務量 FY2028 年增", "比例", 1.4, 1.0, 0.5, AS, "無 Intuit 揭露；逐年以 gt_dec 衰減；三情境分化為假設", ""),
    "dp": ("每任務實現單價逐年變動（FY2028 起）", "比例/年", -0.03, -0.08, -0.15, AS, "無揭露；AI 讓價格參照點重設、走向成果計價的壓力為假設", ""),
    "ds": ("代理加深（＋）或繞過（−）記錄系統對線上產品營收年增的額外影響（FY2028 起）", "百分點/年", 0.01, 0.0, -0.015, AS, "命題核心：Intuit Assist 以 QuickBooks 的帳務資料加深（＋）或外部模型繞過記帳介面（−）；無量化證據；基準 0", ""),
    "tp_w": ("情境權重", "比例", 0.25, 0.5, 0.25, AS, "原則第 4 節預設 25／50／25", ""),
}
for _k, _v in SETS.items():
    for _i, _row in enumerate(INP):
        if _row[0] == _k:
            INP[_i] = _row[:4] + ((datetime.date.fromisoformat(_v) if isinstance(_v, str) else _v),) + _row[5:]

ws = SH["In"]
ws["A1"] = "Intuit 個股模型 輸入頁（藍字＝輸入；黑字＝公式）。金額 US$ M（百萬美元），會計年度為 7 月制（FY2027＝2026-08-01～2027-07-31）。"
ws["A2"] = "基準欄 E 進主模型；D／F（敏感度低／高）只用於 Sens 頁一次動一個參數，不進目標價。情境專屬列（鍵尾 A／B／C）由「情境驅動對照」節並列。本版未做事前驗證。"
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因"], 1):
    c = ws.cell(3, j, h); c.font = BOLD; c.fill = HDR
IR = {}
r = 4
for key, label, unit, lo, base, hi, tag, src, inc in INP:
    IR[key] = r
    ws.cell(r, 1, key); ws.cell(r, 2, label); ws.cell(r, 3, unit)
    for col, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            c = ws.cell(r, col, v); c.font = BLUE
            if isinstance(v, datetime.date): c.number_format = "yyyy-mm-dd"
    ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, inc)
    r += 1
for pre, (label, unit, a, b, c_, tag, src, inc) in SC.items():
    for s, v in zip("ABC", (a, b, c_)):
        k = f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}"
        IR[k] = r
        ws.cell(r, 1, k); ws.cell(r, 2, f"情境 {s}：{label}"); ws.cell(r, 3, unit)
        ws.cell(r, 5, v).font = BLUE
        ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, inc)
        r += 1
r += 1
ws.cell(r, 1, "J. 情境驅動對照（純展示；A 樂觀／B 基準／C 保守）").font = BOLD
r += 1
for j, h in enumerate(["鍵", "項目", "單位", "情境 A", "情境 B", "情境 C", "標記", "說明"], 1):
    ws.cell(r, j, h).font = BOLD
SCN_H = r
r += 1
SCN_ROWS = {}
for pre, key in (("rho_tt", "scn_rho_tt"), ("rho_ck", "scn_rho_ck"), ("gt0", "scn_gt0"), ("dp", "scn_dp"), ("ds", "scn_ds"), ("tp_w", "scn_w")):
    ks = [f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}" for s in "ABC"]
    ws.cell(r, 1, key); ws.cell(r, 2, SC[pre][0]); ws.cell(r, 3, SC[pre][1])
    for j, k in zip((4, 5, 6), ks):
        ws.cell(r, j, f"=E{IR[k]}")
    ws.cell(r, 7, "Derived"); ws.cell(r, 8, "引用 In 頁 " + "／".join(ks) + "；三情境並排，只引用上方輸入列")
    SCN_ROWS[key] = r
    r += 1
IN_LAST = r


def I(key):
    return f"In!$E${IR[key]}"


def _fp():
    return hashlib.sha256(json.dumps([(k, (ws.cell(IR[k], 5).value if not isinstance(ws.cell(IR[k], 5).value, datetime.date) else str(ws.cell(IR[k], 5).value))) for k in sorted(IR)], ensure_ascii=False).encode()).hexdigest()[:12]


fp0 = _fp()

# ---------------------------------------------------------------- 年度欄位
YEARS = ["FY2024", "FY2025", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032", "FY2033"]
YC = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YEARS)}
HIST = ["FY2024", "FY2025", "FY2026"]
# ---------------------------------------------------------------- Q 頁
Q = SH["Q"]
Q["A1"] = "Q 頁：公司法定申報的歷史數字（US$ M，每股為美元）；會計年度為 7 月制（FY2026＝2025-08-01～2026-07-31）；Q1 欄＝8–10 月。Q1 FY2026 欄取自 Q1 FY2027 10-Q 比較欄（已依 Mailchimp 獨立分部重編）。每格一列出處。"
Q["A2"] = "FY2024 的 Mailchimp 與 Online Services（不含 Mailchimp）未分列（未找到）；公司 FY2026 以前分部口徑為 Global Business Solutions 含 Mailchimp、Consumer 含 Credit Karma 與 ProTax；自 2026-08-01 起 Mailchimp 為獨立營運分部。FY2025／FY2026 的 Mailchimp 分列取自公司 Fact Sheet（Interested-party 文件，數字與 10-K 合計一致）。"
for j, h in enumerate(["指標", "FY2024", "FY2025", "FY2026", "Q1 FY2026", "Q1 FY2027", "單位", "來源", "標記", "來源誘因"], 1):
    Q.cell(3, j, h).font = BOLD
QR = {}
QORDER = ["rev", "rev_svc", "rev_prod", "qbo", "osv_old", "mc", "osv", "dska", "dsks", "gbs_old", "gbs", "tt", "ck", "pt", "cons", "c_svc", "c_prod", "am_t", "sm", "rd", "ga", "am_o", "restr", "ebit",
          "int_exp", "int_oth", "ebt", "tax", "ni", "eps", "sh", "dep", "amort", "sbc", "capex", "wc", "ocf", "cash_pd", "buyb", "seg_gbs_oi", "seg_cons_oi", "seg_mc_oi"]
for key in QORDER:
    d = QD[key]; rr = 4 + len(QR); QR[key] = rr
    Q.cell(rr, 1, d["label"])
    for j, v in enumerate(d["vals"], 2):
        c = Q.cell(rr, j, v)
        if v != nf: c.font = BLUE
    srcs = list(dict.fromkeys(short(s) for s in d["src"] if s != nf))
    tags = d["tags"] or [d["tag"]] * 5
    tg = IP if IP in tags else (DE if DE in tags else D0)
    Q.cell(rr, 7, d["unit"]); Q.cell(rr, 8, "；".join(srcs) + ("｜" + d["basis"] if d["basis"] else "")); Q.cell(rr, 9, tg)
    Q.cell(rr, 10, "公司 IR 事實表（非 SEC 原文；摘要工具轉錄）：FY2025／FY2026 的 Mailchimp 分列" if tg == IP else "")
rr = 4 + len(QR)
QCHK = {}
for key, lab, fm in (("chk_rev", "核對：Service＋Product－合併營收（應為 0）", "={c}{rev_svc}+{c}{rev_prod}-{c}{rev}"),
                     ("chk_gbs", "核對：QBO＋Online Services（含 MC）＋Desktop 兩線－GBS（含 MC 口徑；應為 0）", "={c}{qbo}+{c}{osv_old}+{c}{dska}+{c}{dsks}-{c}{gbs_old}"),
                     ("chk_cons", "核對：TurboTax＋Credit Karma＋ProTax－Consumer（應為 0）", "={c}{tt}+{c}{ck}+{c}{pt}-{c}{cons}"),
                     ("chk_seg", "核對：GBS（含 MC）＋Consumer－合併營收（應為 0）", "={c}{gbs_old}+{c}{cons}-{c}{rev}"),
                     ("chk_ebit", "核對：營收－成本與費用各列－公司揭露營業利益（應為 0）", "={c}{rev}-{c}{c_svc}-{c}{c_prod}-{c}{am_t}-{c}{sm}-{c}{rd}-{c}{ga}-{c}{am_o}-{c}{restr}-{c}{ebit}"),
                     ("chk_ni", "核對：營業利益－利息費用＋利息與其他收入－稅－稅後淨利（應為 0）", "={c}{ebit}-{c}{int_exp}+{c}{int_oth}-{c}{tax}-{c}{ni}")):
    QCHK[key] = rr; Q.cell(rr, 1, lab)
    for j, col in enumerate("BCDEF", 2):
        Q.cell(rr, j, fm.format(c=col, **{k: QR[k] for k in QR}))
    rr += 1
Q.cell(rr, 1, "註：Q1 FY2027 的 Online Services（含 MC）與 GBS（含 MC）為 999＋313、3,083＋313（Derived）；表中 Mailchimp 分列的 FY2025、FY2026 取自公司 Fact Sheet，其合計核對（GBS 不含 MC ＋ MC ＝ GBS 含 MC）在 facts_intuit.py 自檢。")


def QV(key, y):
    return f"Q!${'BCD'[HIST.index(y)]}${QR[key]}"


def Q1(key, which):  # which: 26 或 27
    return f"Q!${'E' if which == 26 else 'F'}${QR[key]}"


# ---------------------------------------------------------------- Q2Q4E 頁（FY2027E＝Q1 實績＋Q2–Q4 預估；稅季集中於 Q3）
E4 = SH["Q2Q4E"]
E4["A1"] = ("Q2Q4E 頁：FY2027E＝Q1 FY2027 實績（Q 頁）＋Q2–Q4 預估。Q2–Q4 FY2026＝FY2026 減 Q1 FY2026（Derived）；Q2–Q4 FY2027E 由 In 頁的年增率與成本率推算。三情境共用（情境分化自 FY2028 起）。"
            "Intuit 稅季（TurboTax、ProTax）營收集中在 Q3（FY2026 Q3 占全年 40%），Q2–Q4 合併處理，不拆季；現金流量以 Q1 實績 FCFF 扣除後按評價日剩餘天數折算（DCF 頁）。US$ M。")
for j, h in enumerate(["項目", "Q2–Q4 FY2026（FY2026−Q1）", "Q2–Q4 FY2027E", "FY2027E（Q1 實績＋Q2–Q4E）", "Q1 FY2027 實績", "Q2–Q4E 驅動"], 1):
    E4.cell(3, j, h).font = BOLD
Q4R = {}
q4lines = [("qbo", "QuickBooks Online Accounting"), ("osv", "Online Services（不含 Mailchimp）"), ("dsk", "Desktop Ecosystem"), ("mc", "Mailchimp"), ("tt", "TurboTax"), ("ck", "Credit Karma"), ("pt", "ProTax"),
           ("rev", "營收（趨勢；不含代理取用費增量）"), ("c_svc", "Cost of service revenue"), ("c_prod", "Cost of product and other revenue"), ("opex", "S&M＋R&D＋G&A"), ("amort", "取得無形資產攤銷（技術＋其他）"),
           ("restr", "重組"), ("ebit", "營業利益（趨勢；推論成本與代理增量另計於 Seg／PL）"), ("dep", "折舊"), ("capex", "資本支出"), ("sbc", "股票薪酬"),
           ("q1_nopat", "Q1 FY2027 NOPAT（營業利益×(1−稅率)）"), ("q1_da", "Q1 FY2027 折舊與攤銷"), ("q1_capex", "Q1 FY2027 資本支出"), ("q1_dwc", "Q1 FY2027 營運資金增加（正值＝流出）"), ("q1_fcff", "Q1 FY2027 FCFF（同模型口徑）")]
for i, (k, lab) in enumerate(q4lines):
    Q4R[k] = 4 + i; E4.cell(4 + i, 1, lab)
qsum = lambda k, c: f"Q!${c}${QR[k]}"
for k, lab in q4lines:
    r_ = Q4R[k]
    if k in ("qbo", "osv", "mc", "tt", "ck", "pt"):
        E4[f"B{r_}"] = f"={qsum(k,'D')}-{qsum(k,'E')}"; E4[f"E{r_}"] = f"={qsum(k,'F')}"
        E4[f"C{r_}"] = f"=B{r_}*(1+{I('g_q_'+k)})"; E4[f"F{r_}"] = f"=\"Q2–Q4 年增 \"&TEXT({I('g_q_'+k)},\"0.0%\")"
    elif k == "dsk":
        E4[f"B{r_}"] = f"=({qsum('dska','D')}+{qsum('dsks','D')})-({qsum('dska','E')}+{qsum('dsks','E')})"; E4[f"E{r_}"] = f"={qsum('dska','F')}+{qsum('dsks','F')}"
        E4[f"C{r_}"] = f"=B{r_}*(1+{I('g_q_dsk')})"; E4[f"F{r_}"] = f"=\"Q2–Q4 年增 \"&TEXT({I('g_q_dsk')},\"0.0%\")"
    elif k == "rev":
        for c in "BCE":
            E4[f"{c}{r_}"] = "=" + "+".join(f"{c}{Q4R[x]}" for x in ("qbo", "osv", "dsk", "mc", "tt", "ck", "pt"))
    elif k == "c_svc":
        E4[f"B{r_}"] = f"={qsum(k,'D')}-{qsum(k,'E')}"; E4[f"E{r_}"] = f"={qsum(k,'F')}"
        E4[f"C{r_}"] = f"=C{Q4R['rev']}*(B{r_}/B{Q4R['rev']}+{I('cs_d27')})"; E4[f"F{r_}"] = "Q2–Q4 FY2026 成本率＋In cs_d27"
    elif k == "c_prod":
        E4[f"B{r_}"] = f"={qsum(k,'D')}-{qsum(k,'E')}"; E4[f"E{r_}"] = f"={qsum(k,'F')}"
        E4[f"C{r_}"] = f"=C{Q4R['rev']}*B{r_}/B{Q4R['rev']}"; E4[f"F{r_}"] = "Q2–Q4 FY2026 成本率持平"
    elif k == "opex":
        E4[f"B{r_}"] = f"=({qsum('sm','D')}+{qsum('rd','D')}+{qsum('ga','D')})-({qsum('sm','E')}+{qsum('rd','E')}+{qsum('ga','E')})"; E4[f"E{r_}"] = f"={qsum('sm','F')}+{qsum('rd','F')}+{qsum('ga','F')}"
        E4[f"C{r_}"] = f"=B{r_}*(1+{I('eta27')}*(C{Q4R['rev']}/B{Q4R['rev']}-1))"; E4[f"F{r_}"] = "Q2–Q4 FY2026 費用 ×(1＋η27 × Q2–Q4 營收年增)"
    elif k == "amort":
        E4[f"B{r_}"] = f"=({qsum('am_t','D')}+{qsum('am_o','D')})-({qsum('am_t','E')}+{qsum('am_o','E')})"; E4[f"E{r_}"] = f"={qsum('am_t','F')}+{qsum('am_o','F')}"
        E4[f"C{r_}"] = f"={I('am27r')}"; E4[f"F{r_}"] = "10-Q 預計攤銷表（FY2027 餘額）"
    elif k == "restr":
        E4[f"B{r_}"] = f"={qsum(k,'D')}-{qsum(k,'E')}"; E4[f"E{r_}"] = f"={qsum(k,'F')}"
        E4[f"C{r_}"] = f"={I('restr27')}"; E4[f"F{r_}"] = "2026 計畫剩餘 11"
    elif k == "ebit":
        for c in "BCE":
            E4[f"{c}{r_}"] = f"={c}{Q4R['rev']}-{c}{Q4R['c_svc']}-{c}{Q4R['c_prod']}-{c}{Q4R['opex']}-{c}{Q4R['amort']}-{c}{Q4R['restr']}"
    elif k == "dep":
        E4[f"B{r_}"] = f"={qsum(k,'D')}-{qsum(k,'E')}"; E4[f"E{r_}"] = f"={qsum(k,'F')}"
        E4[f"C{r_}"] = f"=C{Q4R['rev']}*{I('dep_pct')}"; E4[f"F{r_}"] = "In dep_pct"
    elif k == "capex":
        E4[f"B{r_}"] = f"={qsum(k,'D')}-{qsum(k,'E')}"; E4[f"E{r_}"] = f"={qsum(k,'F')}"
        E4[f"C{r_}"] = f"=C{Q4R['rev']}*{I('capex_pct')}"; E4[f"F{r_}"] = "In capex_pct"
    elif k == "sbc":
        E4[f"B{r_}"] = f"={qsum(k,'D')}-{qsum(k,'E')}"; E4[f"E{r_}"] = f"={qsum(k,'F')}"
        E4[f"C{r_}"] = f"=3*{I('sbc_q')}"; E4[f"F{r_}"] = "3 季 × In sbc_q"
    if k in ("qbo", "osv", "dsk", "mc", "tt", "ck", "pt", "c_svc", "c_prod", "opex", "amort", "restr", "dep", "capex", "sbc"):
        E4[f"D{r_}"] = f"=E{r_}+C{r_}"
    elif k in ("rev", "ebit"):
        E4[f"D{r_}"] = f"=E{r_}+C{r_}"
E4[f"E{Q4R['q1_nopat']}"] = f"={Q1('ebit',27)}-MAX(0,{Q1('ebit',27)})*{I('tax')}"
E4[f"E{Q4R['q1_da']}"] = f"={Q1('dep',27)}+{Q1('amort',27)}"
E4[f"E{Q4R['q1_capex']}"] = f"={Q1('capex',27)}"
E4[f"E{Q4R['q1_dwc']}"] = f"=-{Q1('wc',27)}"
E4[f"E{Q4R['q1_fcff']}"] = f"=E{Q4R['q1_nopat']}+E{Q4R['q1_da']}-E{Q4R['q1_capex']}-E{Q4R['q1_dwc']}"
for k in ("q1_nopat", "q1_da", "q1_capex", "q1_dwc", "q1_fcff"):
    E4[f"F{Q4R[k]}"] = "Q1 實績（Q 頁）依模型 FCFF 口徑重組；DCF 頁自 FY2027 FCFF 扣除"
rr_ = 4 + len(q4lines) + 1
E4.cell(rr_, 1, "註：Q1 FY2027 資本支出為現金流量表 Purchases of property and equipment 75（季報未單列內部使用軟體資本化）；FY2026 全年含內部使用軟體資本化 46。營運資金與稅款的季節性（Q1 流出、Q3 回補）使 Q1 FCFF 偏低，所以 Q2–Q4 FCFF＝FY2027E FCFF 減 Q1 實績。")

# ---------------------------------------------------------------- Seg 頁（命題模組＋營收分部）
S = SH["Seg"]
S["A1"] = ("命題模組（雙向）：記錄系統加深 × 代理取用費（增量；歸 GBS）對上通用模型取代自助報稅與繞過 Credit Karma 轉介（侵蝕；Consumer）。"
           "QuickBooks Online 與 Online Services 沿「無代理替代的對照路徑」成長，情境以 ds 分化；TurboTax 與 Credit Karma 的對照路徑成長減去 風險比例 ex × 年縮減率 rho；"
           "代理取用費增量＝任務數 × 每任務實現單價；推論成本＝任務數 × 每任務 token × Tokenomics 市場價。")
S["A2"] = "FY2027 為 Q1 實績加 Q2–Q4 預估（Q2Q4E 頁），三情境相同。代理取用費增量與 AI 淨效果為本模型拆分（Assumed／Analogy），不是公司揭露；公司未揭露 AI 營收。"
TOP = {}
tops = [("pf", "有效新鮮輸入價（US$／百萬 token；組合價，route＝1 時全 Luna）", "=IF({route}=1,{fL},{mL}*{fL}+{mT}*{fT}+{mS}*{fS})"),
        ("pc", "有效快取輸入價（US$／百萬 token）", "=IF({route}=1,{cL},{mL}*{cL}+{mT}*{cT}+{mS}*{cS})"),
        ("po", "有效輸出價（US$／百萬 token）", "=IF({route}=1,{oL},{mL}*{oL}+{mT}*{oT}+{mS}*{oS})"),
        ("cpa_usd", "每個計價任務的推論成本（US$；含 token 價格倍數 tk_pscale）", None),
        ("cpa", "每個計價任務的推論成本（US$；FY2027 價格水準；報表幣別為美元，無匯率換算）", None),
        ("cpa_full", "對照：以模型商全成本計的每任務成本（US$；IF_FullCostDefault_Sol VR200 基準，只作成本下限對照，不進模型）", None)]
for i, (k, lab, fm) in enumerate(tops):
    TOP[k] = 4 + i; S.cell(4 + i, 1, lab)
    if fm:
        S[f"C{4+i}"] = fm.format(route=I("route"), **{n: I("tkp_" + n) for n in ("fL", "cL", "oL", "fT", "cT", "oT", "fS", "cS", "oS")}, mL=I("mix_L"), mT=I("mix_T"), mS=I("mix_S"))
S[f"C{TOP['cpa_usd']}"] = f"={I('ctx_m')}*({I('tok_fresh')}*C{TOP['pf']}+{I('tok_cache')}*C{TOP['pc']}+{I('tok_dec')}*C{TOP['po']})/1000000*{I('tk_pscale')}"
S[f"C{TOP['cpa']}"] = f"=C{TOP['cpa_usd']}"
S[f"C{TOP['cpa_full']}"] = f"={I('ctx_m')}*({I('tok_fresh')}+{I('tok_cache')}+{I('tok_dec')})*{TKI['IF_FullCostDefault_Sol']['values']['VR200 NVL72']['基準']}/1000000"
SEGLAB = ["gcq", "gco", "tasks", "price", "agent", "qbo_cf", "osv_cf", "tt_cf", "ck_cf", "qbo", "osv", "dsk", "gbs", "tt", "ck", "pt", "cons", "mc", "rev", "eros", "incr", "inf", "net", "inf_full", "chk_gbs", "chk_cons", "chk_seg"]
LABS = {"gcq": "QuickBooks Online 對照路徑年增（無代理替代）", "gco": "Online Services 對照路徑年增（無代理替代）", "tasks": "代理計價任務數（十億次）", "price": "每任務實現單價（US$）",
        "agent": "代理取用費增量營收（命題子列；歸 GBS）", "qbo_cf": "QuickBooks Online：無 AI 替代的對照路徑", "osv_cf": "Online Services（不含 MC）：無 AI 替代的對照路徑",
        "tt_cf": "TurboTax：無 AI 替代的對照路徑", "ck_cf": "Credit Karma：無 AI 替代的對照路徑",
        "qbo": "QuickBooks Online Accounting", "osv": "Online Services（不含 Mailchimp）", "dsk": "Desktop Ecosystem", "gbs": "Global Business Solutions（不含 Mailchimp）",
        "tt": "TurboTax", "ck": "Credit Karma", "pt": "ProTax", "cons": "Consumer", "mc": "Mailchimp", "rev": "合併營收",
        "eros": "AI 淨效果之一：對照路徑減實際（TurboTax、Credit Karma 侵蝕；線上產品含加深或繞過；負值＝加深）", "incr": "AI 淨效果之二：代理取用費增量", "inf": "AI 淨效果之三：推論成本（Tokenomics 市場價）",
        "net": "AI 淨效果（增量 − 侵蝕 − 推論成本）", "inf_full": "對照：以模型商全成本計的推論成本（只作成本下限對照，不進模型）",
        "chk_gbs": "檢查：QBO＋Online Services＋Desktop＋代理取用費－GBS", "chk_cons": "檢查：TurboTax＋Credit Karma＋ProTax－Consumer", "chk_seg": "檢查：GBS＋Consumer＋Mailchimp－合併營收"}
SR = {}
SEG0 = 14
for si, s in enumerate("ABC"):
    r0 = SEG0 + si * (len(SEGLAB) + 4)
    S.cell(r0, 1, f"情境 {s}（{ {'A':'樂觀：被通用模型取代低、代理加深、任務量與單價佳','B':'基準','C':'保守：被通用模型取代高、代理繞過、任務量與單價差'}[s] }）").font = BOLD
    for y, c in YC.items():
        S[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); S[f"{c}{r0+1}"].font = BOLD
    S.cell(r0 + 1, 1, "US$ M 除另註")
    rows = {k: r0 + 2 + i for i, k in enumerate(SEGLAB)}
    SR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items():
        S.cell(rw, 1, LABS[k])
    for y, c in YC.items():
        p = chr(ord(c) - 1); yi = YEARS.index(y)
        R = lambda k: f"{c}{rows[k]}"
        P_ = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            for k in ("qbo", "tt", "ck", "pt", "cons", "rev"):
                S[R(k)] = f"={QV(k, y)}"
            S[R("dsk")] = f"={QV('dska', y)}+{QV('dsks', y)}"
            if y == "FY2024":
                for k in ("osv", "mc", "gbs"): S[R(k)] = nf
                S[R("chk_gbs")] = f"={QV('qbo', y)}+{QV('osv_old', y)}+{QV('dska', y)}+{QV('dsks', y)}-{QV('gbs_old', y)}"
                S[R("chk_seg")] = f"={QV('gbs_old', y)}+{QV('cons', y)}-{QV('rev', y)}"
            else:
                S[R("osv")] = f"={QV('osv', y)}"; S[R("mc")] = f"={QV('mc', y)}"; S[R("gbs")] = f"={QV('gbs', y)}"
                S[R("chk_gbs")] = f"={R('qbo')}+{R('osv')}+{R('dsk')}-{R('gbs')}"
                S[R("chk_seg")] = f"={R('gbs')}+{R('cons')}+{R('mc')}-{R('rev')}"
            S[R("chk_cons")] = f"={R('tt')}+{R('ck')}+{R('pt')}-{R('cons')}"
            for k in ("agent", "tasks", "price", "inf", "inf_full", "incr", "eros", "net", "gcq", "gco"):
                S[R(k)] = nf if k in ("agent", "tasks", "price") else None
            for k in ("qbo_cf", "osv_cf", "tt_cf", "ck_cf"):
                S[R(k)] = (f"={R(k[:-3])}" if not (y == "FY2024" and k == "osv_cf") else nf)
            continue
        if y == "FY2027":
            for k in ("qbo", "osv", "dsk", "mc", "tt", "ck", "pt"):
                S[R(k)] = f"=Q2Q4E!$D${Q4R[k]}"
            for k in ("qbo", "osv", "tt", "ck"):
                S[R(k + "_cf")] = f"={R(k)}"
            S[R("gcq")] = f"={R('qbo')}/{P_('qbo')}-1"; S[R("gco")] = f"={R('osv')}/{P_('osv')}-1"
            S[R("price")] = f"={I('p0')}*{I('tk_pscale')}^{I('link_pass')}"
            S[R("agent")] = f"={I('ag27')}"; S[R("tasks")] = f"={R('agent')}/({R('price')}*1000)"
        else:
            n = yi - 3
            S[R("gcq")] = f"={P_('gcq')}*{I('gc_dec')}"; S[R("gco")] = f"={P_('gco')}*{I('gc_dec')}"
            S[R("qbo_cf")] = f"={P_('qbo_cf')}*(1+{R('gcq')})"; S[R("osv_cf")] = f"={P_('osv_cf')}*(1+{R('gco')})"
            S[R("qbo")] = f"={P_('qbo')}*(1+{R('gcq')}+{I('ds_'+s)})"; S[R("osv")] = f"={P_('osv')}*(1+{R('gco')}+{I('ds_'+s)})"
            S[R("tt_cf")] = f"={P_('tt_cf')}*(1+{I('g_tt')})"; S[R("tt")] = f"={P_('tt')}*(1+{I('g_tt')}-{I('ex_tt')}*{I('rho_tt_'+s)})"
            S[R("ck_cf")] = f"={P_('ck_cf')}*(1+{I('g_ck')})"; S[R("ck")] = f"={P_('ck')}*(1+{I('g_ck')}-{I('ex_ck')}*{I('rho_ck_'+s)})"
            S[R("pt")] = f"={P_('pt')}*(1+{I('g_pt')})"; S[R("dsk")] = f"={P_('dsk')}*(1+{I('g_dsk')})"; S[R("mc")] = f"={P_('mc')}*(1+{I('g_mc')})"
            S[R("price")] = f"={P_('price')}*(1+{I('dp_'+s)})"
            S[R("tasks")] = f"={P_('tasks')}*(1+{I('gt0_'+s)}*{I('gt_dec')}^{n-1})"
            S[R("agent")] = f"={R('tasks')}*{R('price')}*1000"
        S[R("gbs")] = f"={R('qbo')}+{R('osv')}+{R('dsk')}+{R('agent')}"
        S[R("cons")] = f"={R('tt')}+{R('ck')}+{R('pt')}"
        S[R("rev")] = f"={R('gbs')}+{R('cons')}+{R('mc')}"
        S[R("incr")] = f"={R('agent')}"
        S[R("eros")] = f"=({R('qbo_cf')}+{R('osv_cf')}+{R('tt_cf')}+{R('ck_cf')})-({R('qbo')}+{R('osv')}+{R('tt')}+{R('ck')})"
        S[R("inf")] = f"={R('tasks')}*$C${TOP['cpa']}*(1+{I('pd_tok')})^{max(yi-3,0)}*1000"
        S[R("inf_full")] = f"={R('tasks')}*$C${TOP['cpa_full']}*1000"
        S[R("net")] = f"={R('incr')}-{R('eros')}-{R('inf')}"
        S[R("chk_gbs")] = f"={R('qbo')}+{R('osv')}+{R('dsk')}+{R('agent')}-{R('gbs')}"
        S[R("chk_cons")] = f"={R('tt')}+{R('ck')}+{R('pt')}-{R('cons')}"
        S[R("chk_seg")] = f"={R('gbs')}+{R('cons')}+{R('mc')}-{R('rev')}"
SEG_END = SEG0 + 3 * (len(SEGLAB) + 4)
S.cell(SEG_END, 1, "註：Tokenomics 價格兩欄：(1) 軟體公司向模型商購買的市場價（Luna／Terra／Sol 三層公開價，組合比例為 Analogy）進模型；(2) 全成本（IF_FullCostDefault_Sol）只列為成本下限對照。每任務 token 數取 Tokenomics 工作負載（任務向量第 1 欄＝一般聊天基準）乘 ctx_m 倍（Assumed）；Intuit 未揭露每任務 token。")

# ---------------------------------------------------------------- PL 頁
P = SH["PL"]
P["A1"] = ("損益表（US GAAP；公司的 non-GAAP 自 FY2027 起不再排除股票薪酬，本模型不預測 non-GAAP）：官方營運分部自 2026-08-01 起為 Global Business Solutions、Consumer、Mailchimp 三個"
           "（FY2026 以前為 GBS 含 Mailchimp 與 Consumer 兩個）；Consumer 內含 TurboTax、Credit Karma、ProTax 三條營收線。命題子列為代理取用費增量（歸 GBS）。")
P["A2"] = "FY2024A–FY2026A 取自 Q 頁；FY2027E＝Q1 實績加 Q2–Q4 預估（Q2Q4E 頁）；FY2028E–FY2033E 為情境預測。金額 US$ M，EPS 為美元。FY2024 的 Mailchimp 分列未找到。"
PLB = ["rev", "c_svc", "inf", "c_prod", "cogs", "gp", "opex", "amort", "oth_op", "ebit", "da", "capex", "nopat", "dwc", "fcff", "sbc", "fcf_u", "oth", "fcf_cf", "fcfl", "ebt", "taxx", "ni", "nci", "shs", "eps"]
PLL = {"rev": "營收", "c_svc": "Cost of service revenue（不含代理推論）", "inf": "代理推論成本（併入 Cost of service 的增量）", "c_prod": "Cost of product and other revenue", "cogs": "營業成本（不含取得無形資產攤銷）", "gp": "毛利（不含取得無形資產攤銷；公司損益表把技術攤銷列於營業成本）",
       "opex": "營業費用（S&M＋R&D＋G&A）", "amort": "取得無形資產攤銷（技術＋其他）", "oth_op": "重組", "ebit": "營業利益（US GAAP）", "da": "折舊與攤銷", "capex": "資本支出",
       "nopat": "NOPAT（營業利益−MAX(0,營業利益)×稅率；股票薪酬不加回）", "dwc": "營運資金增加（正值＝流出）", "fcff": "無槓桿自由現金流 FCFF", "sbc": "股票薪酬",
       "fcf_u": "無槓桿、股票薪酬加回的自由現金流（FCFF＋股票薪酬；對照用）", "oth": "利息與其他淨額（含長期投資損益；預測期不含損益）", "fcf_cf": "有槓桿、股票薪酬加回的自由現金流（FCFF＋股票薪酬＋稅後業外淨額；對照用）",
       "fcfl": "收支關卡用：FCFF＋稅後業外淨額－股利", "ebt": "稅前利益", "taxx": "所得稅", "ni": "稅後淨利（合併）", "nci": "非控制權益", "shs": "加權稀釋股數（M）", "eps": "稀釋 EPS（US$）"}
PR = {}
BASE0 = 70
for si, s in enumerate("ABC"):
    r0 = BASE0 + si * (len(PLB) + 4)
    P.cell(r0, 1, f"情境 {s} 損益與現金流").font = BOLD
    for y, c in YC.items():
        P[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); P[f"{c}{r0+1}"].font = BOLD
    rows = {k: r0 + 2 + i for i, k in enumerate(PLB)}
    PR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items():
        P.cell(rw, 1, f"情境 {s}｜{PLL[k]}")
    sr = SR[s]
    for y, c in YC.items():
        p = chr(ord(c) - 1); yi = YEARS.index(y)
        R = lambda k: f"{c}{rows[k]}"
        Pv = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            P[R("rev")] = f"={QV('rev', y)}"
            P[R("c_svc")] = f"={QV('c_svc', y)}"; P[R("inf")] = 0; P[R("c_prod")] = f"={QV('c_prod', y)}"
            P[R("cogs")] = f"={R('c_svc')}+{R('inf')}+{R('c_prod')}"; P[R("gp")] = f"={R('rev')}-{R('cogs')}"
            P[R("opex")] = f"={QV('sm', y)}+{QV('rd', y)}+{QV('ga', y)}"; P[R("amort")] = f"={QV('am_t', y)}+{QV('am_o', y)}"; P[R("oth_op")] = f"={QV('restr', y)}"
            P[R("ebit")] = f"={QV('ebit', y)}"
            P[R("da")] = f"={QV('dep', y)}+{QV('amort', y)}"; P[R("capex")] = f"={QV('capex', y)}"; P[R("sbc")] = f"={QV('sbc', y)}"
            P[R("dwc")] = f"=-{QV('wc', y)}"
            P[R("ebt")] = f"={QV('ebt', y)}"; P[R("taxx")] = f"={QV('tax', y)}"; P[R("ni")] = f"={QV('ni', y)}"
            P[R("eps")] = f"={QV('eps', y)}"; P[R("shs")] = f"={QV('sh', y)}"; P[R("oth")] = f"={R('ebt')}-{R('ebit')}"
            P[R("nci")] = 0
            continue
        P[R("rev")] = f"=Seg!{c}{sr['rev']}"; P[R("inf")] = f"=Seg!{c}{sr['inf']}"
        if y == "FY2027":
            P[R("c_svc")] = f"=Q2Q4E!$D${Q4R['c_svc']}"; P[R("c_prod")] = f"=Q2Q4E!$D${Q4R['c_prod']}"
            P[R("opex")] = f"=Q2Q4E!$D${Q4R['opex']}"; P[R("amort")] = f"=Q2Q4E!$D${Q4R['amort']}"; P[R("oth_op")] = f"=Q2Q4E!$D${Q4R['restr']}"
            P[R("da")] = f"=Q2Q4E!$D${Q4R['dep']}+Q2Q4E!$D${Q4R['amort']}"; P[R("capex")] = f"=Q2Q4E!$D${Q4R['capex']}"; P[R("sbc")] = f"=Q2Q4E!$D${Q4R['sbc']}"
            P[R("oth")] = f"=({Q1('int_oth',27)}-{Q1('int_exp',27)})+0.75*{I('oth_run_n')}"
            P[R("taxx")] = f"={Q1('tax',27)}+({R('ebt')}-{Q1('ebt',27)})*{I('tax')}"
            P[R("shs")] = f"={I('sh27')}"
        else:
            sg = f"Seg!{p}{sr['rev']}-Seg!{p}{sr['agent']}"
            P[R("c_svc")] = f"=(Seg!{c}{sr['rev']}-Seg!{c}{sr['agent']})*({Pv('c_svc')}/({sg})+{I('cs_dr')})"
            P[R("c_prod")] = f"=(Seg!{c}{sr['rev']}-Seg!{c}{sr['agent']})*{Pv('c_prod')}/({sg})"
            P[R("opex")] = f"={Pv('opex')}*(1+{I('opx_eta')}*({R('rev')}/{Pv('rev')}-1))"
            P[R("amort")] = f"={I('am'+c.translate({ord('G'):'28',ord('H'):'29',ord('I'):'30',ord('J'):'31',ord('K'):'32',ord('L'):'33'}))}"
            P[R("oth_op")] = 0
            P[R("da")] = f"={R('rev')}*{I('dep_pct')}+{R('amort')}"; P[R("capex")] = f"={R('rev')}*{I('capex_pct')}"
            P[R("sbc")] = f"={R('rev')}*{I('sbc_pct')}"
            P[R("oth")] = f"={I('oth_run_n')}"
            P[R("taxx")] = f"={R('ebt')}*{I('tax')}"
            P[R("shs")] = f"={Pv('shs')}*(1-{I('bb')})"
        P[R("cogs")] = f"={R('c_svc')}+{R('inf')}+{R('c_prod')}"
        P[R("gp")] = f"={R('rev')}-{R('cogs')}"
        P[R("ebit")] = f"={R('gp')}-{R('opex')}-{R('amort')}-{R('oth_op')}"
        P[R("nopat")] = f"={R('ebit')}-MAX(0,{R('ebit')})*{I('tax')}"
        P[R("dwc")] = f"={I('wc_k')}*({R('rev')}-{Pv('rev')})"
        P[R("fcff")] = f"={R('nopat')}+{R('da')}-{R('capex')}-{R('dwc')}"
        P[R("fcf_u")] = f"={R('fcff')}+{R('sbc')}"
        P[R("fcf_cf")] = f"={R('fcf_u')}+{R('oth')}*(1-{I('tax')})"
        P[R("fcfl")] = f"={R('fcff')}+{R('oth')}*(1-{I('tax')})-{I('dps_run')}*{I('sh_out')}"
        P[R("ebt")] = f"={R('ebit')}+{R('oth')}"
        P[R("ni")] = f"={R('ebt')}-{R('taxx')}"
        P[R("nci")] = 0
        P[R("eps")] = f"=({R('ni')}-{R('nci')})/{R('shs')}"
PL_END = BASE0 + 3 * (len(PLB) + 4)
b = PR["B"]
STD = ["營收", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業利益", "營業利益率", "其他收入", "稅前利益", "所得稅", "稅後淨利", "淨利率", "EPS（US GAAP 稀釋，美元）", "淨利年增率"]
P.cell(4, 1, "標準損益表（US GAAP；US$ M，EPS 為美元；情境 B）：FY2024A–FY2026A 實績、FY2027E（Q1 實績＋Q2–Q4 預估）、FY2028E–FY2033E 預測").font = BOLD
for y, c in YC.items():
    P[f"{c}5"] = y + ("A" if y in HIST else "E"); P[f"{c}5"].font = BOLD
P.cell(5, 1, "項目")
STR = {n: 6 + i for i, n in enumerate(STD)}
for n, rw in STR.items(): P.cell(rw, 1, n)
for y, c in YC.items():
    p = chr(ord(c) - 1)
    ref = lambda k: f"{c}{b[k]}"
    P[f"{c}{STR['營收']}"] = f"={ref('rev')}"
    P[f"{c}{STR['營收年增率']}"] = f"={c}{STR['營收']}/{p}{STR['營收']}-1" if y != "FY2024" else nf
    P[f"{c}{STR['營業成本']}"] = f"={ref('cogs')}"
    P[f"{c}{STR['毛利']}"] = f"={ref('gp')}"
    P[f"{c}{STR['毛利率']}"] = f"={c}{STR['毛利']}/{c}{STR['營收']}"
    P[f"{c}{STR['營業費用']}"] = f"={ref('opex')}+{ref('amort')}+{ref('oth_op')}"
    P[f"{c}{STR['營業利益']}"] = f"={ref('ebit')}"
    P[f"{c}{STR['營業利益率']}"] = f"={c}{STR['營業利益']}/{c}{STR['營收']}"
    P[f"{c}{STR['其他收入']}"] = f"={ref('oth')}"
    P[f"{c}{STR['稅前利益']}"] = f"={ref('ebt')}"
    P[f"{c}{STR['所得稅']}"] = f"={ref('taxx')}"
    P[f"{c}{STR['稅後淨利']}"] = f"={ref('ni')}"
    P[f"{c}{STR['淨利率']}"] = f"={c}{STR['稅後淨利']}/{c}{STR['營收']}"
    P[f"{c}{STR['EPS（US GAAP 稀釋，美元）']}"] = f"={ref('eps')}"
    P[f"{c}{STR['淨利年增率']}"] = f"={c}{STR['稅後淨利']}/{p}{STR['稅後淨利']}-1" if y != "FY2024" else nf
P.cell(STR["淨利年增率"] + 1, 1, "營業費用列含取得無形資產攤銷與重組；毛利不含取得無形資產攤銷（公司損益表把技術攤銷列於營業成本，GAAP 毛利率較表列低約 0.8 點）。FY2026 其他收入含長期投資已實現與未實現利得 180；預測期不預測損益。")
P.cell(23, 1, "分部營收（情境 B；官方營運分部與營收線）").font = BOLD
SEGP = {"Global Business Solutions": "gbs", "Consumer": "cons", "Mailchimp": "mc", "營收合計（三個營運分部合計）": "rev",
        "QuickBooks Online Accounting": "qbo", "Online Services（不含 Mailchimp）": "osv", "Desktop Ecosystem": "dsk", "代理取用費增量（命題子列；歸 GBS）": "agent",
        "TurboTax": "tt", "Credit Karma": "ck", "ProTax": "pt"}
SPR = {}
for i, (lab, k) in enumerate(SEGP.items()):
    rw = 24 + i; SPR[lab] = rw
    P.cell(rw, 1, lab)
    for y, c in YC.items():
        P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
CK = 24 + len(SEGP) + 1
P.cell(CK - 1, 1, "對帳（應為 0）").font = BOLD
CKL = ["檢查：分部合計 − 合併營收（三情境）", "檢查：GBS 子列合計 − GBS（三情境）", "檢查：Consumer 子列合計 − Consumer（三情境）", "檢查：營收 Service＋Product − 公司揭露合併營收（歷史年度；實績期）", "檢查：營業利益 − (毛利 − 營業費用 − 攤銷 − 重組)（全期）"]
for i, lab in enumerate(CKL): P.cell(CK + i, 1, lab)
for y, c in YC.items():
    P[f"{c}{CK}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk_seg']})" for s in "ABC") + ")"
    P[f"{c}{CK+1}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk_gbs']})" for s in "ABC") + ")"
    P[f"{c}{CK+2}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk_cons']})" for s in "ABC") + ")"
    P[f"{c}{CK+3}"] = f"=ABS({QV('rev_svc', y)}+{QV('rev_prod', y)}-{QV('rev', y)})" if y in HIST else 0
    P[f"{c}{CK+4}"] = "=MAX(" + ",".join(f"ABS(PL!{c}{PR[s]['ebit']}-({c}{PR[s]['gp']}-{c}{PR[s]['opex']}-{c}{PR[s]['amort']}-{c}{PR[s]['oth_op']}))" for s in "ABC") + ")"

# ---------------------------------------------------------------- DCF 頁
Dp = SH["DCF"]
Dp["A1"] = ("DCF（FCFF 標準規格）：明確期 FY2027E 剩餘期間（評價日至 2027-07-31）～FY2033E；永續價值 ＝ NOPAT(FY2033)×(1+g)×(1−g÷RONIC)÷(WACC−g)，折現到 FY2033 年底；期中折現。評價日＝股價基準日。三情境各算一次。")
Dp["A2"] = ("WACC 由 Val 頁推出（讀 In 頁基準欄，不讀敏感度欄）。FY2027E 因稅季集中於 Q3，不用日數比例直接乘全年：現值＝(FY2027E FCFF − Q1 實績 FCFF)×(評價日至 2027-07-31 的天數 ÷ Q2–Q4 的 273 天)；"
            "折現時點用評價日至年底的年數÷2。股票薪酬與營收各有同法的計入比例列。")
DR = {}
DROWS = ["fcff", "q1", "share", "shs", "shr", "frac", "t", "df", "pv", "tvt", "chk", "tv_ebit", "tv_ratio", "tv_ref", "tv_flag", "mcx", "mcpv"]
DLAB = {"fcff": "FCFF", "q1": "Q1 FY2027 實績 FCFF（已在資產負債表現金內，不計入）", "share": "現金流計入比例（FY2027：(1−Q1÷全年)×剩餘天數÷273；其餘 1）", "shs": "股票薪酬計入比例（同法；加回對照用）",
        "shr": "營收計入比例（同法；反向 DCF 用）", "frac": "年數（FY2027＝評價日至 2027-07-31 的天數÷365；折現時點用）", "t": "折現時點（年）", "df": "折現因子", "pv": "現值",
        "tvt": "永續價值折現時點（年；FY2033 年底）", "chk": "檢查：FCFF 各列加總（NOPAT＋折舊−資本支出−營運資金增加）−FCFF（應為 0）", "tv_ebit": "終端年（FY2033E）營業利益", "tv_ratio": "終點年 FCFF ÷ NOPAT",
        "tv_ref": "對照：1 − g ÷ RONIC（永續價值公式隱含的 FCFF ÷ NOPAT）", "tv_flag": "終值假設是否自洽（終端年營業利益為負＝不自洽）",
        "mcx": "Mailchimp 出售案：扣除的稅後分部貢獻（開關為 0 時為 0）", "mcpv": "Mailchimp 出售案：扣除貢獻的現值"}
DSTEP = len(DROWS) + 3
DAYS = f"(DATE(2027,7,31)-{I('px_date')})"
for si, s in enumerate("ABC"):
    r0 = 4 + si * DSTEP
    DR[s] = {k: r0 + 1 + i for i, k in enumerate(DROWS)}
    Dp.cell(r0, 1, f"情境 {s}").font = BOLD
    for y in YEARS[3:]:
        Dp[f"{YC[y]}{r0}"] = y + "E"
    for k in DROWS:
        Dp.cell(DR[s][k], 1, f"情境 {s}｜{DLAB[k]}")
    d = DR[s]
    for y in YEARS[3:]:
        c = YC[y]; i = YEARS.index(y) - 3
        Dp[f"{c}{d['fcff']}"] = f"=PL!{c}{PR[s]['fcff']}"
        if i == 0:
            Dp[f"{c}{d['q1']}"] = f"=Q2Q4E!$E${Q4R['q1_fcff']}"
            Dp[f"{c}{d['share']}"] = f"=(1-{c}{d['q1']}/{c}{d['fcff']})*({DAYS}+{I('gap_sw')}*({I('px_date')}-DATE(2026,10,31)))/273"
            Dp[f"{c}{d['shs']}"] = f"=(1-{Q1('sbc',27)}/PL!{c}{PR[s]['sbc']})*({DAYS}+{I('gap_sw')}*({I('px_date')}-DATE(2026,10,31)))/273"
            Dp[f"{c}{d['shr']}"] = f"=(1-{Q1('rev',27)}/PL!{c}{PR[s]['rev']})*({DAYS}+{I('gap_sw')}*({I('px_date')}-DATE(2026,10,31)))/273"
            Dp[f"{c}{d['frac']}"] = f"={DAYS}/365"
            Dp[f"{c}{d['t']}"] = f"={c}{d['frac']}/2"
        else:
            for k in ("share", "shs", "shr", "frac"): Dp[f"{c}{d[k]}"] = 1
            Dp[f"{c}{d['t']}"] = f"=$F{d['frac']}+{i-1}+0.5"
        Dp[f"{c}{d['df']}"] = f"=1/(1+Val!$B$WACCROW)^{c}{d['t']}"
        Dp[f"{c}{d['pv']}"] = f"={c}{d['fcff']}*{c}{d['share']}*{c}{d['df']}"
        _mcf = f"MAX(0,MIN({DAYS},DATE(2027,7,31)-{I('mc_close')}))/365" if i == 0 else "1"
        Dp[f"{c}{d['mcx']}"] = f"={I('mc_sale')}*Seg!{c}{SR[s]['mc']}*{I('mc_marg')}*(1-{I('tax')})*{_mcf}"
        Dp[f"{c}{d['mcpv']}"] = f"={c}{d['mcx']}*{c}{d['df']}"
        Dp[f"{c}{d['chk']}"] = f"={c}{d['fcff']}-(PL!{c}{PR[s]['nopat']}+PL!{c}{PR[s]['da']}-PL!{c}{PR[s]['capex']}-PL!{c}{PR[s]['dwc']})"
    Dp[f"L{d['tvt']}"] = f"=$F{d['frac']}+6"
    Dp[f"L{d['tv_ebit']}"] = f"=PL!L{PR[s]['ebit']}"
    Dp[f"L{d['tv_ratio']}"] = f"=L{d['fcff']}/PL!L{PR[s]['nopat']}"
    Dp[f"L{d['tv_ref']}"] = "=1-Val!$B$GROW/Val!$B$RONICROW"
    Dp[f"L{d['tv_flag']}"] = f'=IF(L{d["tv_ebit"]}<0,"終值假設不自洽","通過")'

# ---------------------------------------------------------------- Val 頁
V = SH["Val"]
VR = {}
vrows = ["intro", "hint", "blank0", "cap", "px", "px_date", "tp_date", "dcf_tp", "comp_tp", "tp", "up", "val_rec", "gate", "gate_b", "gate_chk", "rec", "tp_ref", "sp1", "wh", "ke", "kd", "kdat", "wacc", "ronic", "g", "emkt", "dmkt", "ewt",
         "sp2", "ndh", "cashx", "ndebt", "netcash", "nci", "sh", "dps", "sp3", "sumh", "pvx", "tvpv", "ev", "eq", "vps0", "dcf12", "tvsh", "mc_loss", "mc_proc", "sp4", "ch", "rv", "psm", "ps_eq", "ps_nci", "psc12", "mc_rv", "sp5", "scenh", "wa", "wb", "wc", "chk_w",
         "sp6", "peerh", "pp1", "pp2", "pp3", "pp4", "pp5", "pp6", "pp_med", "pp_n", "pp_own", "pp_ratio", "pp_own_hist", "pp_rev", "rm_cur_tp", "rm_cur_up", "rm_flip", "rm_low", "rm_vs_low", "sp7", "dh", "d_sbc", "d_lev", "d_rel", "d_mult", "d_tot", "d_raw", "uh", "u_dcf", "u_comp", "u_adj", "u_tot",
         "sp8", "sbh", "sb_pvx", "sb_tvpv", "sb_ev", "sb_eq", "sb_vps0", "sb_dcf12", "sb_tp", "sb_up", "sb_tpw",
         "sp9", "sbch", "sbc_last", "sbc_fy26", "sbc_q1", "g13", "sp10", "tvh", "tv_chk", "g3h", "g3_a", "g3_b", "g3_c", "g3_d", "g3_e", "g3"]
for i, k in enumerate(vrows): VR[k] = 1 + i
FRAC = f"({DAYS}/365)"
V.cell(VR["intro"], 1, "估值：DCF（FCFF）與 Comparable（P／S 主腿：同業中位 P／S × rel_mult × 目標日 TTM 營收，÷ 流通股數；市值型倍數不再扣非控制權益）以 50／50 加權；本模型不另設 P／FCF 對照腿（Intuit 的自由現金流季節性強、與同業的股票薪酬口徑不一致）。目標價為 12 個月後（評價日＋12 個月）。三情境 25／50／25。上檔空間不是年化報酬。")
V.cell(VR["hint"], 1, "口徑一致：PS／PSG 歷史相對值已內含本公司與同業的利潤率差，主腿用 P／S。同業為 SAP、CRM、NOW、ADBE、WDAY、ADSK 六家（美國 GAAP 或 IFRS，美元；P／S 為無單位比值）；價格日 " + PPD + "（逾期 " + str(PP["n_stale"]) + " 家，標示）。")
V.cell(VR["cap"], 1, "結論（情境加權）").font = BOLD


def vrow(k, label, b=None, c=None, d=None, e=None):
    r_ = VR[k]; V.cell(r_, 1, label)
    for col, v in zip("BCDE", (b, c, d, e)):
        if v is not None: V[f"{col}{r_}"] = v


vrow("px", "現價（US$）", f"={I('px')}")
vrow("px_date", "股價基準日", f"={I('px_date')}"); V[f"B{VR['px_date']}"].number_format = "yyyy-mm-dd"
vrow("tp_date", "目標時點（股價基準日＋12 個月）", f"=EDATE({I('px_date')},12)"); V[f"B{VR['tp_date']}"].number_format = "yyyy-mm-dd"
wr = lambda s: I("tp_w" + s)
vrow("dcf_tp", "DCF 目標價（情境加權；US$）", f"={wr('A')}*C{VR['dcf12']}+{wr('B')}*D{VR['dcf12']}+{wr('C')}*E{VR['dcf12']}")
vrow("comp_tp", "Comparable 目標價（P／S 主腿；情境加權；US$）", f"={wr('A')}*C{VR['psc12']}+{wr('B')}*D{VR['psc12']}+{wr('C')}*E{VR['psc12']}")
vrow("tp", "加權目標價（DCF 與 Comparable 加權；US$）", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
vrow("up", "上檔空間（相對現價）", f"=B{VR['tp']}/B{VR['px']}-1")
vrow("val_rec", "估值評等（依上檔空間五級；未套收支關卡）", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))')
vrow("gate", "收支關卡（FY2027–FY2031 自由現金流扣股利合計；US$ M；情境 A／B／C）", None, *(f"=SUM(PL!F{PR[s_]['fcfl']}:J{PR[s_]['fcfl']})" for s_ in "ABC"))
vrow("gate_b", "入不敷出判定用（情境 B 收支合計；US$ M）", f"=D{VR['gate']}")
vrow("gate_chk", "收支關卡判定", f'=IF(B{VR["gate_b"]}>=0,"通過（FY2027–FY2031 自由現金流扣股利合計為正）","不通過（資金缺口，不得買進）")')
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate_b"]}<0,OR(B{VR["val_rec"]}="買進",B{VR["val_rec"]}="強力買進")),"收支不足",B{VR["val_rec"]})')
vrow("tp_ref", "只看 Comparable 的目標價（上檔空間見右）", f"=B{VR['comp_tp']}", f"=B{VR['comp_tp']}/B{VR['px']}-1")
V.cell(VR["wh"], 1, "折現率（DCF）").font = BOLD
vrow("ke", "股權成本 ke（rf＋β×ERP；β＝Blume 調整＝0.67×原始＋0.33）", f"={I('rf')}+(0.67*{I('beta_raw')}+0.33)*{I('erp')}")
vrow("kd", "稅前債務成本（rf＋利差）", f"={I('rf')}+{I('kd_sp')}")
vrow("kdat", "稅後債務成本", f"=B{VR['kd']}*(1-{I('tax')})")
vrow("emkt", "股權市值（US$ M；現價×評價股數）", f"={I('px')}*B{VR['sh']}")
vrow("dmkt", "債務本金＋租賃負債（US$ M；依 In 頁計入開關）", f"=B{VR['ndebt']}")
vrow("ewt", "股權權重", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})")
vrow("wacc", "WACC", f"=B{VR['ewt']}*B{VR['ke']}+(1-B{VR['ewt']})*B{VR['kdat']}+{I('wacc_adj')}")
vrow("ronic", "RONIC（＝WACC＋利差）", f"=B{VR['wacc']}+{I('ronic_sp')}")
vrow("g", "永續成長率", f"={I('g_tv')}")
V.cell(VR["ndh"], 1, "淨現金（2026-10-31 資產負債表；US$ M）").font = BOLD
vrow("cashx", "現金＋短期投資＋長期投資×計入比例（不含客戶資金與受限現金）", f"={I('cash')}+{I('inv_st')}+{I('inv_lt')}*{I('inv_lt_hc')}")
vrow("ndebt", "債務本金（優先票據＋擔保循環信貸×計入開關）＋營業租賃負債×計入開關", f"={I('debt_n')}+{I('debt_s')}*{I('sec_in')}+{I('lease')}*{I('lease_in')}")
vrow("netcash", "淨現金（負值＝淨債務）", f"=B{VR['cashx']}-B{VR['ndebt']}")
vrow("nci", "非控制權益（2026-10-31 帳面；US$ M）", f"={I('nci_bs')}")
vrow("sh", "評價股數（M）＝封面流通股＋服務型 RSU＋選擇權庫藏股法淨股數", f"={I('sh_out')}+{I('rsu_vest')}+MAX(0,{I('opt_n')}*(1-{I('opt_k')}/{I('px')}))")
vrow("dps", "期間股利（US$/股；持有期間）", f"=IF({I('dps_sw')}=1,{I('dps_run')},{QV('cash_pd','FY2026')}/B{VR['sh']})")
V.cell(VR["sumh"], 1, "DCF 彙總（三情境）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sumh']}"] = lab
for si, s in enumerate("ABC"):
    col = "CDE"[si]
    pvr = DR[s]["pv"]; d = DR[s]
    V[f"{col}{VR['pvx']}"] = f"=SUM(DCF!F{pvr}:L{pvr})"
    V[f"{col}{VR['tvpv']}"] = f"=IF({I('tv_alt')}=1,DCF!L{d['fcff']},PL!L{PR[s]['nopat']}*(1-$B${VR['g']}/$B${VR['ronic']}))*(1+$B${VR['g']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!L{d['tvt']}"
    V[f"{col}{VR['ev']}"] = f"={col}{VR['pvx']}+{col}{VR['tvpv']}"
    V[f"{col}{VR['mc_loss']}"] = f"=SUM(DCF!F{d['mcpv']}:L{d['mcpv']})+{I('mc_sale')}*Seg!L{SR[s]['mc']}*{I('mc_marg')}*(1-{I('tax')})*(1-$B${VR['g']}/$B${VR['ronic']})*(1+$B${VR['g']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!L{d['tvt']}"
    V[f"{col}{VR['mc_proc']}"] = f"={I('mc_sale')}*({I('mc_cash')}+{I('mc_stock')})"
    V[f"{col}{VR['eq']}"] = f"=MAX({col}{VR['ev']}-{col}{VR['mc_loss']},0)+$B${VR['netcash']}-$B${VR['nci']}+{col}{VR['mc_proc']}"
    V[f"{col}{VR['vps0']}"] = f"={col}{VR['eq']}/$B${VR['sh']}"
    V[f"{col}{VR['dcf12']}"] = f"={col}{VR['vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
    V[f"{col}{VR['tvsh']}"] = f"={col}{VR['tvpv']}/{col}{VR['ev']}"
    V[f"{col}{VR['rv']}"] = f"={FRAC}*PL!F{PR[s]['rev']}+(1-{FRAC})*PL!G{PR[s]['rev']}"
    V[f"{col}{VR['psm']}"] = f"={I('ps_peer')}*{I('cm_adj')}"
    V[f"{col}{VR['mc_rv']}"] = f"={FRAC}*Seg!F{SR[s]['mc']}+(1-{FRAC})*Seg!G{SR[s]['mc']}"
    V[f"{col}{VR['ps_eq']}"] = f"=({col}{VR['rv']}-{I('mc_sale')}*{col}{VR['mc_rv']})*{col}{VR['psm']}+{col}{VR['mc_proc']}"
    V[f"{col}{VR['ps_nci']}"] = 0
    V[f"{col}{VR['psc12']}"] = f"=({col}{VR['ps_eq']}-{col}{VR['ps_nci']})/{I('sh_out')}"
vrow("mc_loss", "Mailchimp 出售案：扣除的分部貢獻現值（明確期＋永續；開關為 0 時為 0；US$ M）"); vrow("mc_proc", "Mailchimp 出售案：加對價（現金＋買方股票面額；開關為 0 時為 0；US$ M）")
vrow("mc_rv", "Mailchimp 目標日 TTM 營收（出售案自 Comparable 營收扣除；US$ M）")
vrow("pvx", "明確期 FCFF 現值（US$ M）"); vrow("tvpv", "永續價值現值（US$ M）"); vrow("ev", "企業價值 EV（US$ M）"); vrow("eq", "股權價值（（EV−Mailchimp 出售扣除，下限 0）＋淨現金−非控制權益＋出售對價；US$ M；G9 第 1 條，EV 原始讀數見上列）")
vrow("vps0", "每股價值（評價日；US$）"); vrow("dcf12", "DCF 情境目標價（12 個月後＝每股價值×(1+ke)−股利；US$）"); vrow("tvsh", "永續價值占 EV 比例")
V.cell(VR["ch"], 1, "Comparable（目標日 TTM 營收 × 同業中位 P／S × rel_mult）").font = BOLD
vrow("rv", "目標日 TTM 營收（FY2027E 與 FY2028E 按日數加權；US$ M）")
vrow("psm", "套用倍數（同業中位 P／S，價格日 " + PPD + "，分母期間 TTM；× rel_mult）")
vrow("ps_eq", "P／S 股權價值（目標日；US$ M）"); vrow("ps_nci", "減：非控制權益（市值型倍數已不含非控制權益，不再扣；固定為 0）"); vrow("psc12", "Comparable 情境目標價（P／S 主腿；US$）")
V.cell(VR["scenh"], 1, "情境權重與加權").font = BOLD
for col, nm in zip("CDE", "ABC"): V[f"{col}{VR['wa']}"] = f"={wr(nm)}"
V.cell(VR["wa"], 1, "情境權重 A／B／C")
vrow("wb", "情境加權目標價（各情境 DCF 與 Comparable 加權；US$）", None, *(f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['psc12']}" for c in "CDE"))
vrow("wc", "各情境上檔空間", None, *(f"={c}{VR['wb']}/$B${VR['px']}-1" for c in "CDE"))
vrow("chk_w", "檢查：情境加權目標價與加權目標價之差（應為 0）", f"=ABS({I('tp_wA')}*C{VR['wb']}+{I('tp_wB')}*D{VR['wb']}+{I('tp_wC')}*E{VR['wb']}-B{VR['tp']})")
V.cell(VR["peerh"], 1, "同業 P／S（TTM；市值÷最新 TTM 營收；家數 6，少於 8 不做迴歸）").font = BOLD
for j, h in enumerate(["P／S", "市值（百萬，原幣）", "TTM 營收（百萬，原幣）", "價格日", "幣別", "逾期（相對現價日超過 2 個交易日）"], 2):
    V.cell(VR["peerh"], j, h).font = BOLD
pcsv = {r["代號"]: r for r in PPCSV}
PEERS = ["SAP", "CRM", "NOW", "ADBE", "WDAY", "ADSK"]
for i, tk_ in enumerate(PEERS):
    r_ = VR[f"pp{i+1}"]; rw = pcsv[tk_]
    V.cell(r_, 1, tk_)
    V.cell(r_, 3, float(rw["市值（百萬，幣別同左）"])).font = BLUE; V.cell(r_, 4, float(rw["最新 TTM 營收（百萬）"])).font = BLUE
    V.cell(r_, 2, f"=C{r_}/D{r_}")
    V.cell(r_, 5, datetime.date.fromisoformat(rw["價格日"])).number_format = "yyyy-mm-dd"; V.cell(r_, 5).font = BLUE
    V.cell(r_, 6, rw["幣別"])
    V.cell(r_, 7, f'=IF(NETWORKDAYS(E{r_},{I("px_date")})-1>2,"逾期","")')
vrow("pp_med", "同業中位數 P／S（TTM）", f"=MEDIAN(B{VR['pp1']}:B{VR['pp6']})")
vrow("pp_n", "家數", f"=COUNT(B{VR['pp1']}:B{VR['pp6']})")
r_ = VR["pp_own"]; V.cell(r_, 1, "Intuit 自身 P／S（" + PXS + "；市值＝收盤×流通股數；TTM 營收＝FY2026−Q1 FY2026＋Q1 FY2027）")
V.cell(r_, 3, f"={I('px')}*{I('sh_out')}"); V.cell(r_, 4, f"={QV('rev','FY2026')}-{Q1('rev',26)}+{Q1('rev',27)}")
V.cell(r_, 2, f"=C{r_}/D{r_}"); V.cell(r_, 5, PXD).number_format = "yyyy-mm-dd"; V.cell(r_, 6, "USD")
vrow("pp_ratio", "Intuit 現行 P／S ÷ 同業中位數", f"=B{VR['pp_own']}/B{VR['pp_med']}")
vrow("pp_own_hist", "對照：資料庫歷史相對 P／S 中位（本公司÷同業；PS 讀數）", f"={I('rel_ps')}")
vrow("pp_rev", "隱含重估（rel_mult ÷ 現行相對值 − 1；現行相對值＝Intuit 現行 P／S ÷ 同業中位；正值＝Comparable 假設相對位置自現行回到歷史下緣）", f"={I('cm_adj')}/B{VR['pp_ratio']}-1")
V[f"B{VR['pp_rev']}"].number_format = "0.0%"
_CP1 = f"(B{VR['comp_tp']}/{I('cm_adj')})"  # Comparable 每股（rel_mult＝1）
vrow("rm_cur_tp", "對照：rel_mult＝現行相對值（上一列比值）時的加權目標價（Comparable 對 rel_mult 線性，其餘不變；US$）", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*(B{VR['pp_ratio']}*{_CP1})")
vrow("rm_cur_up", "對照：rel_mult＝現行相對值時的上檔空間（評等依 25%／50% 界線判讀）", f"=B{VR['rm_cur_tp']}/B{VR['px']}-1"); V[f"B{VR['rm_cur_up']}"].number_format = "0.0%"
vrow("rm_flip", "評等翻轉門檻：維持「買進」（上檔空間高於 25%）所需的 rel_mult 下限（其餘不變；低於此值評等降為中立）", f"=((1.25*B{VR['px']}-{I('w_dcf')}*B{VR['dcf_tp']})/(1-{I('w_dcf')}))/{_CP1}"); V[f"B{VR['rm_flip']}"].number_format = "0.000"
vrow("rm_low", "對照：PS 歷史相對值 20 季最低（資料庫）", f"={I('rel_ps_low')}"); V[f"B{VR['rm_low']}"].number_format = "0.000"
vrow("rm_vs_low", "現行相對值 ÷ 20 季最低 − 1（負值＝現行比歷史最低還低；可能是結構改變而非暫時偏低）", f"=B{VR['pp_ratio']}/B{VR['rm_low']}-1"); V[f"B{VR['rm_vs_low']}"].number_format = "0.0%"
V.cell(VR["dh"], 1, "DCF 與 Comparable 的落差分解（情境 B；US$／股；公式）").font = BOLD
vrow("d_sbc", "股票薪酬口徑：DCF 不加回股票薪酬；加回版 DCF 較高（同業 P／S 倍數以不扣股票薪酬的營收市值為基礎，口徑較接近加回版）", f"=D{VR['sb_dcf12']}-D{VR['dcf12']}")
vrow("d_lev", "淨現金與非控制權益：DCF 加淨現金減 NCI；P／S 市值法已內含於倍數（此處為 DCF 中該項的反向）", f"=-(B{VR['netcash']}-B{VR['nci']})*(1+B{VR['ke']})/B{VR['sh']}")
vrow("d_rel", "相對倍數調整：Comparable − Comparable÷rel_mult（rel_mult＞1 時為正，＜1 時為負）", f"=D{VR['psc12']}-(D{VR['ps_eq']}/{I('cm_adj')})/{I('sh_out')}")
vrow("d_mult", "倍數與口徑殘差（同業原始 P／S 倍數相對加回版 DCF；含利潤率差、成長差、折現）", f"=D{VR['psc12']}-D{VR['dcf12']}-B{VR['d_sbc']}-B{VR['d_lev']}-B{VR['d_rel']}")
vrow("d_tot", "落差合計（Comparable 目標價 − DCF 目標價；情境 B）", f"=D{VR['psc12']}-D{VR['dcf12']}")
vrow("d_raw", "對照：同業原始倍數（rel_mult＝1）的 Comparable 目標價 − DCF 目標價（情境 B；US$／股）", f"=(D{VR['ps_eq']}/{I('cm_adj')})/{I('sh_out')}-D{VR['dcf12']}")
V.cell(VR["sbh"], 1, "DCF（股票薪酬加回）讀數：只作對照，不進加權目標價（工作單 G5 第 3 條）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sbh']}"] = lab
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]; d = DR[s_]
    V[f"{col}{VR['sb_pvx']}"] = f"={col}{VR['pvx']}+SUMPRODUCT(PL!F{PR[s_]['sbc']}:L{PR[s_]['sbc']},DCF!F{d['shs']}:L{d['shs']},DCF!F{d['df']}:L{d['df']})"
    V[f"{col}{VR['sb_tvpv']}"] = f"=IF({I('tv_alt')}=1,DCF!L{d['fcff']}+PL!L{PR[s_]['sbc']},(PL!L{PR[s_]['nopat']}+PL!L{PR[s_]['sbc']})*(1-$B${VR['g']}/$B${VR['ronic']}))*(1+$B${VR['g']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!L{d['tvt']}"
    V[f"{col}{VR['sb_ev']}"] = f"={col}{VR['sb_pvx']}+{col}{VR['sb_tvpv']}"
    V[f"{col}{VR['sb_eq']}"] = f"=MAX({col}{VR['sb_ev']},0)+$B${VR['netcash']}-$B${VR['nci']}"
    V[f"{col}{VR['sb_vps0']}"] = f"={col}{VR['sb_eq']}/$B${VR['sh']}"
    V[f"{col}{VR['sb_dcf12']}"] = f"={col}{VR['sb_vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
V.cell(VR["sb_pvx"], 1, "加回後明確期現值（FCFF＋股票薪酬；US$ M）"); V.cell(VR["sb_tvpv"], 1, "加回後永續價值現值（(NOPAT＋股票薪酬)×(1−g÷RONIC)；US$ M）")
V.cell(VR["sb_ev"], 1, "加回後企業價值（US$ M）"); V.cell(VR["sb_eq"], 1, "加回後股權價值（EV 下限 0；US$ M）"); V.cell(VR["sb_vps0"], 1, "加回後每股價值（評價日；US$；股數未計股票薪酬稀釋）")
V.cell(VR["sb_dcf12"], 1, "加回後 DCF 情境目標價（12 個月後；US$）")
vrow("sb_tp", "DCF（股票薪酬加回）目標價（情境加權；US$；不進加權目標價）", f"={wr('A')}*C{VR['sb_dcf12']}+{wr('B')}*D{VR['sb_dcf12']}+{wr('C')}*E{VR['sb_dcf12']}")
vrow("sb_up", "DCF（股票薪酬加回）目標價相對現價", f"=B{VR['sb_tp']}/B{VR['px']}-1")
vrow("sb_tpw", "對照：以加回版 DCF 取代 DCF 的加權目標價（US$；僅對照）", f"={I('w_dcf')}*B{VR['sb_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
V.cell(VR["uh"], 1, "上檔空間三段歸因（原則第 47 條；加權上檔空間＝三項合計）").font = BOLD
vrow("u_dcf", "DCF 貢獻（DCF 目標價權重 ×（DCF 目標價 ÷ 現價 − 1））", f"={I('w_dcf')}*(B{VR['dcf_tp']}/B{VR['px']}-1)")
C0 = f"(({wr('A')}*(C{VR['ps_eq']}-C{VR['ps_nci']}*{I('cm_adj')})+{wr('B')}*(D{VR['ps_eq']}-D{VR['ps_nci']}*{I('cm_adj')})+{wr('C')}*(E{VR['ps_eq']}-E{VR['ps_nci']}*{I('cm_adj')}))/{I('cm_adj')}/{I('sh_out')})"
vrow("u_comp", "未調整 Comparable 貢獻（rel_mult＝1 的 Comparable）", f"=(1-{I('w_dcf')})*({C0}/B{VR['px']}-1)")
vrow("u_adj", "相對倍數調整貢獻（rel_mult − 1 的部分；基準為歷史相對倍數）", f"=(1-{I('w_dcf')})*(B{VR['comp_tp']}-{C0})/B{VR['px']}")
vrow("u_tot", "加權上檔空間（檢查：等於上列三項合計）", f"=B{VR['u_dcf']}+B{VR['u_comp']}+B{VR['u_adj']}")
V.cell(VR["sbch"], 1, "股票薪酬占營收量測（G13：現金流量表口徑，明確期最後一年高於 15% 才適用延伸期收斂）").font = BOLD
vrow("sbc_last", "明確期最後一年（FY2033E）股票薪酬占營收（情境 B；現金流量表口徑）", f"=PL!L{PR['B']['sbc']}/PL!L{PR['B']['rev']}"); V[f"B{VR['sbc_last']}"].number_format = "0.0%"
vrow("sbc_fy26", "對照：FY2026 實績股票薪酬占營收", f"={QV('sbc','FY2026')}/{QV('rev','FY2026')}"); V[f"B{VR['sbc_fy26']}"].number_format = "0.0%"
vrow("sbc_q1", "對照：Q1 FY2027 實績股票薪酬占營收", f"={Q1('sbc',27)}/{Q1('rev',27)}"); V[f"B{VR['sbc_q1']}"].number_format = "0.0%"
vrow("g13", "G13 是否適用（最後一年占營收高於 15% 才適用）", f'=IF(B{VR["sbc_last"]}>0.15,"適用（須延伸期收斂；本版未做）","不適用（低於 15%）")')
V.cell(VR["tvh"], 1, "終值自洽檢查（DCF 規格 v1.1；只標示，不擋建置）").font = BOLD
vrow("tv_chk", "終值假設是否自洽（任一情境終端年 EBIT 為負，或三情境 EV 排序與情境好壞不一致）",
     f'=IF(OR(DCF!L{DR["A"]["tv_ebit"]}<0,DCF!L{DR["B"]["tv_ebit"]}<0,DCF!L{DR["C"]["tv_ebit"]}<0,C{VR["ev"]}<D{VR["ev"]},D{VR["ev"]}<E{VR["ev"]}),"終值假設不自洽（該情境 DCF 不作估值依據）","通過")')
V.cell(VR["g3h"], 1, "G3 合理性關卡（觸發須診斷並寫入 README；本列只標示）").font = BOLD
vrow("g3_a", "DCF 目標價 ÷ 現價（低於 0.25 或高於 4 觸發）", f"=B{VR['dcf_tp']}/B{VR['px']}"); V[f"B{VR['g3_a']}"].number_format = "0.00"
vrow("g3_b", "最小情境 EV（US$ M；負值觸發）", f"=MIN(C{VR['ev']}:E{VR['ev']})")
vrow("g3_c", "模型 FY2027E 營收 ÷ 公司指引中點 − 1（超過 ±10% 觸發；指引為 Interested-party 對照）", f"=PL!F{STR['營收']}/AVERAGE(23081,23365)-1"); V[f"B{VR['g3_c']}"].number_format = "0.0%"
vrow("g3_d", "模型 FY2027E 營業利益 ÷ 公司指引中點 − 1（超過 ±10% 觸發；GAAP OI 指引 7,408–7,490）", f"=PL!F{STR['營業利益']}/AVERAGE(7408,7490)-1"); V[f"B{VR['g3_d']}"].number_format = "0.0%"
vrow("g3_e", "評等是否為強力買進或強力放空（G3 觸發條件）", f'=IF(OR(B{VR["rec"]}="強力買進",B{VR["rec"]}="強力放空"),"是","否")')
vrow("g3", "G3 關卡結果", f'=IF(OR(B{VR["g3_a"]}<0.25,B{VR["g3_a"]}>4,B{VR["g3_b"]}<0,ABS(B{VR["g3_c"]})>0.1,ABS(B{VR["g3_d"]})>0.1,B{VR["g3_e"]}="是"),"觸發（須診斷；見 README）","未觸發")')
# 回填 DCF 頁對 Val 列的參照
for row in Dp.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "WACCROW" in c.value: c.value = c.value.replace("WACCROW", str(VR["wacc"]))
        if isinstance(c.value, str) and "GROW" in c.value and "$B$GROW" in c.value: c.value = c.value.replace("$B$GROW", f"$B${VR['g']}")
        if isinstance(c.value, str) and "RONICROW" in c.value: c.value = c.value.replace("RONICROW", str(VR["ronic"]))

# ---------------------------------------------------------------- RevDCF 頁
RD = SH["RevDCF"]
RV = {}
RD["A1"] = "反向 DCF：現價隱含什麼。以情境 B 路徑為底，兩個封閉解（DCF 對營業利益率與營收規模都是線性）；隱含 WACC 需整本重算，本版未做（Sens 頁有 WACC ±1pt、rf、ERP 與永續成長率案例）。"
RD["A2"] = "讀法：隱含值是「DCF 每股價值（評價日）＝現價」的點，不是評等門檻。"
rv_rows = [("lab", "項目"), ("v0", "情境 B 每股價值（評價日；US$）"), ("px", "現價（US$）"), ("gap", "現價與 DCF 每股價值之差（股權價值；US$ M）"),
           ("k_m", "營業利益率全期平移 1 個百分點對股權價值的影響（US$ M）"), ("d_m", "現價隱含的營業利益率平移（百分點）"), ("m_fy32", "情境 B FY2033 營業利益率"), ("m_imp", "現價隱含的 FY2033 營業利益率"),
           ("ev0", "情境 B 企業價值（US$ M）"), ("ev_imp", "現價隱含的企業價值（US$ M）"), ("scale", "現價隱含的營收規模倍數（相對情境 B；FCFF 與營收同比例）"),
           ("ps_imp", "現價隱含的 P／S 倍數（現價市值÷目標日 TTM 營收，情境 B）"), ("ps_peer", "同業中位數 P／S（TTM）"), ("ps", "分部加總：不適用（本模型 Comparable 以 P／S 主腿，不做分部 EV／S 加總）")]
for i, (k, lab) in enumerate(rv_rows):
    RV[k] = 4 + i; RD.cell(4 + i, 1, lab)
b_ = PR["B"]; dB = DR["B"]
RD[f"B{RV['v0']}"] = f"=Val!D{VR['vps0']}"; RD[f"B{RV['px']}"] = f"=Val!B{VR['px']}"
RD[f"B{RV['gap']}"] = f"=(B{RV['px']}-B{RV['v0']})*Val!B{VR['sh']}"
terms = "+".join(f"PL!{YC[y]}{b_['rev']}*DCF!{YC[y]}{dB['shr']}*DCF!{YC[y]}{dB['df']}" for y in YEARS[3:])
RD[f"B{RV['k_m']}"] = f"=0.01*(1-{I('tax')})*(({terms})+PL!L{b_['rev']}*(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})/(1+Val!B{VR['wacc']})^DCF!L{dB['tvt']})"
RD[f"B{RV['d_m']}"] = f"=B{RV['gap']}/B{RV['k_m']}"
RD[f"B{RV['m_fy32']}"] = f"=PL!L{STR['營業利益率']}"
RD[f"B{RV['m_imp']}"] = f"=B{RV['m_fy32']}+B{RV['d_m']}/100"
RD[f"B{RV['ev0']}"] = f"=Val!D{VR['ev']}"
RD[f"B{RV['ev_imp']}"] = f"=B{RV['px']}*Val!B{VR['sh']}-Val!B{VR['netcash']}+Val!B{VR['nci']}"
RD[f"B{RV['scale']}"] = f"=B{RV['ev_imp']}/B{RV['ev0']}"
RD[f"B{RV['ps_imp']}"] = f"=Val!B{VR['emkt']}/Val!D{VR['rv']}"
RD[f"B{RV['ps_peer']}"] = f"=Val!B{VR['pp_med']}"
RD.cell(RV["ps"], 2, "—")

# ---------------------------------------------------------------- Recon 頁
Rc = SH["Recon"]
Rc["A1"] = "對帳：本模型 vs 公司指引與市場共識（共識與指引為 Interested-party，只作對照、不作基準；找不到者寫「未找到」）。口徑不同者不判定差異。公司 FY2027 指引為 2026-11-19 更新（Credit Karma 下修），不含 Mailchimp 出售。"
RCR = {}
CONS = os.path.join(_HERE, "data", "consensus_intuit.json")
cons = json.load(open(CONS, encoding="utf-8")) if os.path.exists(CONS) else {}
cg = lambda k: cons.get(k, nf)
SBr = SR["B"]
rec_rows = [
    ("h1", "1. 合併層：FY2027E（Q1 實績＋Q2–Q4 預估；情境 B）", None),
    ("rev27", "合併營收（US$ M）", (f"=PL!F{STR['營收']}", 23081, 23365, cg("rev27"), "公司 FY2027 指引 23,081–23,365（+8% 至 +9%）；共識為 Q1 財報前舊頁，見 data/consensus_intuit.json")),
    ("gbs27", "Global Business Solutions（含代理取用費增量；US$ M）", (f"=PL!F{SPR['Global Business Solutions']}", 13068, 13158, nf, "公司指引（不含 Mailchimp）")),
    ("cons27", "Consumer（US$ M）", (f"=PL!F{SPR['Consumer']}", 8757, 8941, nf, "公司指引（TurboTax＋Credit Karma＋ProTax）")),
    ("tt27", "TurboTax（US$ M）", (f"=PL!F{SPR['TurboTax']}", 5377, 5453, nf, "公司指引")),
    ("ck27", "Credit Karma（US$ M）", (f"=PL!F{SPR['Credit Karma']}", 2721, 2826, nf, "公司指引（2026-11-19 自 2,919–2,973 下修）")),
    ("pt27", "ProTax（US$ M）", (f"=PL!F{SPR['ProTax']}", 659, 662, nf, "公司指引")),
    ("mc27", "Mailchimp（US$ M）", (f"=PL!F{SPR['Mailchimp']}", 1256, 1266, nf, "公司指引；2026-11-19 簽約出售（Bending Spoons，約 36.8 億美元，預計 2027 日曆年初交割）未交割，不建模")),
    ("ebit27", "GAAP 營業利益（US$ M）", (f"=PL!F{STR['營業利益']}", 7408, 7490, nf, "公司指引 7,408–7,490（+26% 至 +27%）；本模型含推論成本與代理增量")),
    ("eps27", "GAAP 稀釋 EPS（US$；公司指引 20.12–20.36）", (f"=PL!F{STR['EPS（US GAAP 稀釋，美元）']}", 20.12, 20.36, cg("eps27"), "本模型高於指引約 4%：指引隱含的利息與其他淨額、稅率與本模型（FY2027E 利息與其他淨額約 +30，含 Q1 實績長期投資利得 119；稅率 Q1 實績＋24%）的差異未取得拆解（未查清）；EPS 不進 FCFF 與目標價。共識欄為 non-GAAP 23.80（口徑不同，不判定；" + cg("eps27_note") + "）")),
    ("sbc27", "股票薪酬（US$ M）", (f"=PL!F{PR['B']['sbc']}", 2020, 2020, nf, "公司 FY2027 指引含約 2,020（Interested-party）；本模型為 Q1 實績 495＋3 季假設")),
    ("capex27", "資本支出（US$ M）", (f"=PL!F{PR['B']['capex']}", 255, 255, nf, "公司指引約 255（Interested-party）")),
    ("sh27", "稀釋股數（M）", (f"=PL!F{PR['B']['shs']}", 264, 264, nf, "公司指引約 264")),
    ("h2", "2. 共識與目標價", None),
    ("c1", "FY2027 營收共識（US$ M）", (f"=PL!F{STR['營收']}", None, None, cg("rev27"), cg("rev27_note"))),
    ("c3", "賣方平均目標價與家數", (f"=Val!B{VR['tp']}", None, None, cg("tp"), cg("tp_note"))),
]
r = 3
for k, lab, spec in rec_rows:
    RCR[k] = r
    Rc.cell(r, 1, lab)
    if spec is None:
        Rc.cell(r, 1).font = BOLD
        for j, h in enumerate(["本模型", "指引低", "指引高", "共識", "說明"], 2): Rc.cell(r, j, h).font = BOLD
    else:
        for j, v in enumerate(spec, 2):
            if v is not None: Rc.cell(r, j, v)
    r += 1
Rc.cell(r + 1, 1, "3. 同業日期與口徑").font = BOLD
Rc.cell(r + 2, 1, "同業 P／S 為 SAP、CRM、NOW、ADBE、WDAY、ADSK（%s 收盤，%s；逾期 %d 家）；P／S＝市值÷最新 TTM 營收，部分同業 TTM 為上一個已公布季；SAP 為 IFRS、其餘美國 GAAP，P／S 為比值。未取得 NTM 口徑倍數（原則第 10 節第 7 條），以 TTM 倍數代理。" % (PPD, PPF, PP["n_stale"]))
Rc.cell(r + 3, 1, "4. 最新已公布季為 Q1 FY2027（截至 2026-10-31，2026-11-19 公布）；Q2 FY2027 預計 2027-02 下旬公布。本版 FY2027 為 Q1 實績加 Q2–Q4 預估（Q2Q4E 頁）。")
Rc.cell(r + 4, 1, "5. 公司未揭露：AI 營收、代理任務數、每任務價格、每任務 token 數、TurboTax 與 Credit Karma 受通用模型影響的比例：未找到，皆為 Assumed／Analogy。")
Rc.cell(r + 5, 1, "6. 未找到清單：見 research_intuit.md 第 9 節；另 FY2024 Mailchimp 分列、FY2028 以後賣方共識（付費牆）、績效型 RSU 分列、優先票據信用評等。")
Rc.cell(r + 7, 1, "7. 其他對照與註記").font = BOLD
Rc.cell(r + 8, 1, "FY2026 以前分部口徑：Global Business Solutions 含 Mailchimp（FY2026 12,864）、Consumer（8,584）兩個；自 2026-08-01 起 Mailchimp 為第三個營運分部，Q1 FY2026 已重編；FY2025／FY2026 全年 Mailchimp 分列取自公司 Fact Sheet（Interested-party 文件），與 10-K 合計一致。")
Rc.cell(r + 9, 1, "非 GAAP 口徑自 FY2027 起不再排除股票薪酬（以前年度已重編）；本模型為 GAAP，不預測 non-GAAP，EPS 對照口徑不同者不判定。")
RCR["dom_h"] = r + 11
Rc.cell(r + 11, 1, "8. 主導變數反解：使加權目標價＝現價所需的值（整本重算割線法；原則第 4 條；除標明「評等界線」的一列外，不是評等門檻）").font = BOLD
for j, h in enumerate(["基準值", "反解值", "單位", "說明"], 2): Rc.cell(r + 12, j, h).font = BOLD
kq = json.load(open(KREQ, encoding="utf-8")) if KREQ else None
for i_, row_ in enumerate(kq["rows"] if kq else []):
    for j, v in enumerate([row_["base"], row_["solved"], row_["unit"], row_["note"]], 2): Rc.cell(r + 13 + i_, j, v)
    Rc.cell(r + 13 + i_, 1, row_["label"])
if kq: Rc.cell(r + 13 + len(kq["rows"]), 1, "反解結果對應輸入指紋 " + str(kq["fingerprint"]) + "；" + ("與本檔一致" if kq["fingerprint"] == fp0 else "與本檔不一致（過期，須重跑）"))
nk = len(kq["rows"] if kq else [])
Rc.cell(r + 13 + nk + 2, 1, "9. DCF 股票薪酬加回對照（不進加權目標價）").font = BOLD
Rc.cell(r + 13 + nk + 3, 1, f'="DCF（股票薪酬加回）每股價值（評價日）：情境 A／B／C＝"&TEXT(Val!C{VR["sb_vps0"]},"0.00")&"／"&TEXT(Val!D{VR["sb_vps0"]},"0.00")&"／"&TEXT(Val!E{VR["sb_vps0"]},"0.00")&" 美元；不加回＝"&TEXT(Val!C{VR["vps0"]},"0.00")&"／"&TEXT(Val!D{VR["vps0"]},"0.00")&"／"&TEXT(Val!E{VR["vps0"]},"0.00")&" 美元"')
Rc.cell(r + 13 + nk + 4, 1, f'="DCF（股票薪酬加回）目標價（情境加權）"&TEXT(Val!B{VR["sb_tp"]},"0.00")&" 美元，相對現價 "&TEXT(Val!B{VR["sb_up"]},"0.0%")&"；不加回 DCF 目標價 "&TEXT(Val!B{VR["dcf_tp"]},"0.00")&" 美元；差額來自股票薪酬占營收約 "&TEXT(Val!B{VR["sbc_last"]},"0.0%")&"。"')

# ---------------------------------------------------------------- Sens 頁
Se = SH["Sens"]
Se["A1"] = "敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列與情境權重不列（三情境本身就是情境分析）。另列價格與成本聯動、相對倍數單讀數、相對倍數＝1.00、費用率持平、擔保信貸與租賃處理、股利口徑等組合案例。"
Se["A2"] = "白話標籤欄為「驅動」。Tokenomics 每 MW 持有成本（IF_HoldEcon）本模型不適用（軟體公司不持有算力）。股票薪酬：明確期最後一年（FY2033E）占營收見 Val 頁，低於 G13 門檻 15%，故無延伸期收斂與 G13 敏感度案。DCF 規格第 4 節替代終值法（tv_alt）本模型無延伸期、有鑑別力，已列案。"
fp = fp0
BUILD_ID = f"intuit-v{VER}-{fp}"
sens = json.load(open(SENS, encoding="utf-8")) if SENS else None
Se.cell(3, 1, "build_id"); Se.cell(3, 4, BUILD_ID)
Se.cell(4, 1, "模型狀態"); Se.cell(4, 4, "CURRENT" if (sens and sens.get("fingerprint") == fp) else "STALE")
Se.cell(5, 1, "基準加權目標價（本檔）"); Se.cell(5, 4, f"=Val!B{VR['tp']}")
Se.cell(6, 1, "敏感度重算時的基準加權目標價"); Se.cell(6, 4, sens["base_tp"] if sens else None)
Se.cell(7, 1, "敏感度重算時的輸入指紋"); Se.cell(7, 4, sens["fingerprint"] if sens else None)
hdr_r = 9
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（美元）", "投資建議"], 1):
    Se.cell(hdr_r, j, h).font = BOLD
SE_ROWS = []
if sens:
    rr = hdr_r + 1
    for case in sens["cases"]:
        Se.cell(rr, 1, case["label"]); Se.cell(rr, 2, case["setting"]); Se.cell(rr, 3, case["side"])
        Se.cell(rr, 4, case["tp"]); Se.cell(rr, 5, f"=D{rr}/$D$5-1"); Se.cell(rr, 6, case["key"]); Se.cell(rr, 7, case["dcf"]); Se.cell(rr, 8, f"=G{rr}-Val!$B${VR['dcf_tp']}"); Se.cell(rr, 9, case["rec"])
        SE_ROWS.append(rr); rr += 1
    Se.cell(rr + 1, 1, "註：tp_w（情境權重）與 scn_*（情境驅動）不列：三情境並列已涵蓋；he_*（Tokenomics 持有成本）不適用。")
SE_END = hdr_r + len(SE_ROWS)

# ---------------------------------------------------------------- Sources 頁
So = SH["Sources"]
So["A1"] = "來源與版本"
src_rows = [("Tokenomics 快照", f"{TK['source']['version']}（{TK['source']['file']}；commit {TK['source']['commit'][:7]}）；名稱：IF_TaskTok*、IF_Price*_Luna／Terra／Sol、IF_FullCostDefault_Sol（data/tokenomics_snapshot_v22.6.json）"),
            ("研究包", "software_ai/intuit/data/research_intuit.md、facts_intuit.csv"),
            ("公司申報", "Form 10-K FY2026（SEC 0000896878-26-000037，2026-09-09）；Form 10-Q Q1 FY2027（0000896878-26-000045，2026-11-19）；Q1 FY2027 新聞稿（8-K 附件 99.01，0000896878-26-000043）；Q4 FY2026 新聞稿（0000896878-26-000029，2026-08-25）；Form 10-Q Q1／Q2／Q3 FY2026；8-K Mailchimp 出售（0001193125-26-468834）；公司 IR Q1 FY2027 Fact Sheet"),
            ("同業倍數", "software_ai/data/relmult_hist/out/%s（來源檔 peer_ps.d/%s/intuit.csv；價格＝%s 收盤）；歷史相對倍數 software_ai/data/relmult_hist/out/intuit.json（方法 %s）" % (PPF, PX.DATE, PXF, RM_METHOD)),
            ("市場資料", "Intuit 現價：software_ai/data/px/%s（INTU，%s）；無風險利率：software_ai/data/market_params_%s.json（美國 10 年期，%s）" % (PXF, PXS, PX.DATE, MP["tag"])),
            ("本版事前驗證", "未做")]
for i, (a, b2) in enumerate(src_rows, 3):
    So.cell(i, 1, a); So.cell(i, 2, b2)
So.cell(2, 1, "項目"); So.cell(2, 2, "內容")

# ---------------------------------------------------------------- README 頁
Rm = SH["README"]
Rm["A1"] = (f'="Intuit 個股模型 v{VER}｜市場輸入截止 "&TEXT({I("data_date")},"yyyy-mm-dd")&"（最新已公布季 Q1 FY2027，截至 2026-10-31）｜成品日 "&TEXT({I("build_date")},"yyyy-mm-dd")&"｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜build_id {BUILD_ID}｜本版未做事前驗證"')
Rm["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。"
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
Rm["A3"] = ('="命題（雙向）：AI 對 Intuit 一邊是增量，一邊是侵蝕。增量＝Intuit Assist 與代理把記帳、對帳、報稅自動化後的代理取用費（歸 GBS）與記錄系統（QuickBooks）加深；侵蝕＝通用模型直接取代自助型報稅（TurboTax）與繞過 Credit Karma 的轉介。AI 淨效果＝代理取用費增量 − 對照路徑侵蝕 − 推論成本。情境 B 在 FY2033 的 AI 淨效果為 "'
            f'&TEXT(Seg!L{SBr["net"]}/1000,"0.00")&" 十億美元（代理取用費 "&TEXT(Seg!L{SBr["incr"]}/1000,"0.00")&" − 侵蝕 "&TEXT(Seg!L{SBr["eros"]}/1000,"0.00")&" − 推論成本 "&TEXT(Seg!L{SBr["inf"]}/1000,"0.00")&"）。"')
Rm["A4"] = "命題的可證偽指標：TurboTax 美國聯邦申報件數（FY2026 為 39.0M，年減 2%）與 TurboTax Live 占比（53%）、Credit Karma 各垂直營收（Q1 FY2027 信用卡 −16）、QuickBooks Online 年增（Q1 FY2027 +18.9%）、每任務推論成本占實現單價的比例；任何一項偏離基準區間即須重估。"
Rm["A5"] = (f'="投資建議（在 TurboTax 與 Credit Karma 的被取代率落在情境 A 到 C 區間、推論成本取 Tokenomics 市場價且不降價、同業 P／S 與 Intuit 的歷史相對倍數不變的基準假設下）："&{VB("rec")}&"；估值評等 "&{VB("val_rec")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元，上檔空間 "&TEXT({VB("up")},"0.0%")&"（現價 "&TEXT({VB("px")},"0.00")&" 美元，"&TEXT({VB("px_date")},"yyyy-mm-dd")&" 收盤）；DCF "&TEXT({VB("dcf_tp")},"0.00")&" 美元、Comparable "&TEXT({VB("comp_tp")},"0.00")&" 美元。評等依據與翻轉條件：上檔主要來自 Comparable 腿的相對倍數假設：基準值 "&TEXT({I("cm_adj")},"0.000")&"（取自身近 20 季最低，等於假設相對位置只回到歷史下緣），Intuit 現行相對值為 "&TEXT(Val!B{VR["pp_ratio"]},"0.000")&"，比 20 季歷史最低 "&TEXT({VB("rm_low")},"0.000")&" 還低 "&TEXT(-{VB("rm_vs_low")},"0%")&"，可能是結構改變（市場擔心 AI 侵蝕 TurboTax 與 Credit Karma）而非暫時偏低；相對倍數取現行相對值時加權目標價 "&TEXT({VB("rm_cur_tp")},"0.00")&" 美元（上檔 "&TEXT({VB("rm_cur_up")},"0.0%")&"），評等將由買進降為中立；維持買進需相對倍數至少 "&TEXT({VB("rm_flip")},"0.000")&"（其餘不變）。"&IF(ABS({VB("up")}-0.5)<=0.05,"上檔距強力買進界線（+50%）只有 "&TEXT(ABS({VB("up")}-0.5)*100,"0.0")&" 個百分點。","")')
Rm["A6"] = (f'="一、DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable 目標價 "&TEXT({VB("comp_tp")},"0.00")&" 美元；情境 B 落差 "&TEXT({VB("d_tot")},"0.0")&" 美元＝股票薪酬口徑 "&TEXT({VB("d_sbc")},"0.0")&"、淨現金與非控制權益 "&TEXT({VB("d_lev")},"0.0")&"、相對倍數調整 "&TEXT({VB("d_rel")},"0.0")&"、倍數與口徑殘差 "&TEXT({VB("d_mult")},"0.0")&"。"')
Rm["A7"] = (f'="二、FY2027E 營收 "&TEXT(PL!F{STR["營收"]}/1000,"0.00")&" 十億美元（公司指引 "&TEXT(Recon!C{RCR["rev27"]}/1000,"0.00")&" 至 "&TEXT(Recon!D{RCR["rev27"]}/1000,"0.00")&"）、GAAP 營業利益 "&TEXT(PL!F{STR["營業利益"]},"#,##0")&" 百萬美元（指引 "&TEXT(Recon!C{RCR["ebit27"]},"#,##0")&" 至 "&TEXT(Recon!D{RCR["ebit27"]},"#,##0")&"；指引為 Interested-party 對照）；其中代理取用費約 "&TEXT(Seg!F{SBr["agent"]},"0")&" 百萬美元（Assumed；公司未揭露 AI 營收）。稅季集中 Q3，FY2027 以 Q1 實績加 Q2–Q4 預估。"')
Rm["A8"] = (f'="三、每任務推論成本（Tokenomics 市場價）占實現單價 "&TEXT(Seg!C{TOP["cpa"]}/Seg!F{SBr["price"]},"0%")&"；以模型商全成本計僅約 "&TEXT(Seg!C{TOP["cpa_full"]}/Seg!F{SBr["price"]},"0%")&"（只作下限對照）；FY2027 推論成本約 "&TEXT(Seg!F{SBr["inf"]},"0")&" 百萬美元。"')
Rm["A9"] = (f'="四、現價隱含 FY2033 營業利益率 "&TEXT(RevDCF!B{RV["m_imp"]},"0.0%")&"（情境 B 為 "&TEXT(RevDCF!B{RV["m_fy32"]},"0.0%")&"）；永續價值占 EV 約 "&TEXT(Val!D{VR["tvsh"]},"0%")&"；現價隱含 P／S "&TEXT(RevDCF!B{RV["ps_imp"]},"0.0")&" 倍，同業中位 "&TEXT(RevDCF!B{RV["ps_peer"]},"0.0")&" 倍。股票薪酬占營收：FY2026 實績 "&TEXT({VB("sbc_fy26")},"0.0%")&"、Q1 FY2027 實績 "&TEXT({VB("sbc_q1")},"0.0%")&"、明確期最後一年（FY2033E，現金流量表口徑）"&TEXT({VB("sbc_last")},"0.0%")&"，G13 門檻 15%：「"&{VB("g13")}&"」；終值自洽檢查「"&{VB("tv_chk")}&"」；G3 關卡「"&{VB("g3")}&"」。"')
Rm["A10"] = (f'="五、上檔空間 "&TEXT({VB("u_tot")},"0.0%")&"＝DCF 貢獻 "&TEXT({VB("u_dcf")},"0.0%")&"＋未調整 Comparable 貢獻 "&TEXT({VB("u_comp")},"0.0%")&"＋相對倍數調整貢獻 "&TEXT({VB("u_adj")},"0.0%")&"；相對倍數 rel_mult＝"&TEXT({I("cm_adj")},"0.000")&"（PS 與 PSG 歷史相對值幾何平均是 {(RM["ps_reading"] * RM["psg_reading"]) ** 0.5:.3f}，超出自身近 20 季範圍時取範圍的邊界，Derived；PS 讀數 "&TEXT({I("rel_ps")},"0.000")&"、PSG 讀數限制前 {RM["psg_reading"]:.3f}，兩讀數分歧 "&TEXT({I("rel_div")},"0.0%")&"）；Intuit 現行 P／S 為同業的 "&TEXT(Val!B{VR["pp_ratio"]},"0.00")&" 倍，rel_mult 隱含重估 "&TEXT({VB("pp_rev")},"0.0%")&"；同業中位 P／S "&TEXT({I("ps_peer")},"0.00")&"，Intuit 現行 "&TEXT(Val!B{VR["pp_own"]},"0.00")&"。"')
Rm["A12"] = "v1.3 展示層"
Rm["A13"] = (f'="Intuit："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元（上檔 "&TEXT({VB("up")},"0.0%")&"）；DCF "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable "&TEXT({VB("comp_tp")},"0.00")&" 美元；評等依賴相對倍數：現行相對值 "&TEXT(Val!B{VR["pp_ratio"]},"0.000")&" 下加權目標價 "&TEXT({VB("rm_cur_tp")},"0.00")&" 美元（上檔 "&TEXT({VB("rm_cur_up")},"0.0%")&"，中立），維持買進需相對倍數至少 "&TEXT({VB("rm_flip")},"0.000")&"（基準 "&TEXT({I("cm_adj")},"0.000")&"）；本版未做事前驗證。"')
Rm["A14"] = "本版要點"
Rm["A15"] = "官方營運分部自 2026-08-01 起為 Global Business Solutions、Consumer、Mailchimp 三個（FY2026 10-K 為前兩個，Mailchimp 含在 GBS）；TurboTax、Credit Karma、ProTax 是 Consumer 內的營收線，不是分部。工作單所稱「四個分部」與申報文件不符，以申報文件為準。"
Rm["A16"] = "命題子列（代理取用費增量、對照路徑侵蝕）為本模型拆分（Assumed／Analogy），不是公司揭露；公司未揭露 AI 營收、代理任務數、每任務價格與每任務 token。Mailchimp 出售（2026-11-19 簽約，未交割）基準不建模，Sens 有量化案。"
Rm["A17"] = "推論成本只讀 Tokenomics v22.6 快照，不自行估 token 價格；每任務 token 與模型組合為 Analogy，待 AI供應鏈 登錄。"
Rm["A19"] = (f'="DCF（股票薪酬加回）每股價值（情境 B，評價日）"&TEXT({VB("sb_vps0","D")},"0.00")&" 美元、目標價（情境加權）"&TEXT({VB("sb_tp")},"0.00")&" 美元（相對現價 "&TEXT({VB("sb_up")},"0.0%")&"），不加回的 DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&" 美元；僅作對照，不進加權目標價。"')
Rm["A18"] = "未做事項：事前驗證（本版跳過）；Siliconomics／Wattonomics 三層基準協調不適用（非覆蓋範圍）；Mailchimp 出售交割後的重估、FY2028 以後賣方共識（付費牆，未找到）、優先票據信用評等（未找到）。"
Rm["A20"] = "市場資料日期"
Rm["A21"] = (f'="現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤；無風險利率日期 "&TEXT({I("rf_date")},"yyyy-mm-dd")&IF(NETWORKDAYS({I("rf_date")},{I("px_date")})-1>2,"（逾期）","")&"；同業 P／S 價格日 "&TEXT(MIN(Val!E{VR["pp1"]}:E{VR["pp6"]}),"yyyy-mm-dd")&" 至 "&TEXT(MAX(Val!E{VR["pp1"]}:E{VR["pp6"]}),"yyyy-mm-dd")&"，逾期 "&COUNTIF(Val!G{VR["pp1"]}:G{VR["pp6"]},"逾期")&" 家；同業 TTM 營收為各家上一個已公布季。"')
Rm["A22"] = (f'="主要失效條件（可觀察）：TurboTax 美國聯邦申報件數連兩個稅季年減超過 4%；Credit Karma 營收年增降到 0% 以下；QuickBooks Online 單季年增降到 12% 以下；每任務推論成本占單價超過本頁基準 "&TEXT(Seg!C{TOP["cpa"]}/Seg!F{SBr["price"]},"0%")&" 的兩倍。"')
Rm["A23"] = "風險登錄"
Rm["A24"] = "風險"; Rm["B24"] = "是否建模"; Rm["C24"] = "理由"; Rm["D24"] = "觀察指標"
risks = [("通用模型取代自助型報稅（TurboTax）", "是", "ex_tt × rho_tt 三情境", "美國聯邦申報件數、TurboTax Live 占比"), ("Credit Karma 轉介被代理繞過與信用周期", "是", "ex_ck × rho_ck 三情境；Q2–Q4 成長取下修後趨勢", "Credit Karma 各垂直營收、指引修正"),
         ("推論成本侵蝕毛利", "是", "Tokenomics 市場價與每任務 token；Q2–Q4 成本率 +0.8 點", "Cost of service 占營收比（Q1 FY2027 22.8%，去年同期 21.2%）"),
         ("Mailchimp 出售與其他併購", "否", "2026-11-19 簽約、未交割；方向見 README", "交割公告、回購金額"), ("訴訟與稅務（股東集體訴訟、安大略省集體訴訟、未認列稅務利益 413）", "否", "10-Q 未估計損失；不建模", "法院裁定、10-Q 或有負債附註")]
for i, rk in enumerate(risks, 25):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm.cell(31, 1, "工作表：README、In、Q、Q2Q4E、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources")
Rm["A33"] = "頁"; Rm["B33"] = "輸入"; Rm["C33"] = "推導量"; Rm["D33"] = "因果方向"
mp = [("Seg", "g_q_*、gc_dec、g_tt、g_ck、ex_tt、ex_ck、rho_tt_A／B／C、rho_ck_A／B／C、ds_A／B／C、ag27、p0、gt0_A／B／C、dp_A／B／C、gt_dec、tok_*、ctx_m、mix_*、tkp_*、route、tk_pscale、link_pass、pd_tok", "線上產品、TurboTax、Credit Karma、代理取用費、推論成本、AI 淨效果", "被取代風險 × 年縮減率 → 侵蝕；任務數 × 單價 → 代理取用費；任務數 × token × 市場價 → 推論成本"),
      ("PL", "cs_d27、eta27、opx_eta、cs_dr、dep_pct、capex_pct、wc_k、tax、am*、sbc_*、oth_run_n", "毛利、營業利益、FCFF、淨利、EPS", "營收 − 成本 − 費用 → 營業利益 → NOPAT → FCFF"),
      ("Val", "rf、beta_raw、erp、kd_sp、g_tv、ronic_sp、wacc_adj、tv_alt、w_dcf、cm_adj、ps_peer、淨現金相關", "WACC、DCF、Comparable、加權目標價、評等", "FCFF 折現＋同業 P／S × 相對倍數 × TTM 營收 → 加權"),
      ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")]
for i, rk in enumerate(mp, 34):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm["A39"] = "版本沿革：v0.3（2026-12-24）：相對倍數裡的成長比，兩邊都由過去四季改為目標日往前四季。Intuit 過去四季年增 13.9%，模型 2027 年只有 8.0%；同業中位是 12.4% 與 10.4%。成長由快於同業變成慢於同業，算出的係數低於自身近 20 季最低，取最低值 0.976（前版 1.135）；DCF 不變。v0.2（2026-12-24）：同業比較的股數改用基本流通股（同業市值也是用基本股數算的）、不再另扣非控制性權益；相對倍數限制在自身近 20 季的最低與最高之間（基準 1.135 在範圍內，只有低高區間收窄為 0.976–1.434）；其餘假設不變。v0.1（2026-12-07）工作單 G16 第三批首版：複製 SAP 樣板；7 月制與稅季季節性（Q2Q4E 頁、DCF 現金流計入比例）、三個報告分部、雙向 AI 命題；未做事前驗證。"

# ---------------------------------------------------------------- 樣式與輸出
for ws_ in wb.worksheets:
    ws_.column_dimensions["A"].width = 52
    for col in "BCDEFGHIJKL": ws_.column_dimensions[col].width = 14
wb["In"].column_dimensions["B"].width = 60; wb["In"].column_dimensions["H"].width = 70
wb.defined_names["PL_hdr"] = DefinedName("PL_hdr", attr_text="PL!$C$5:$L$5")
wb.save(OUT)
rowmap = {"IR": IR, "SR": SR, "PR": PR, "STR": STR, "SPR": SPR, "VR": VR, "DR": DR, "RV": RV, "RCR": RCR, "CK": CK, "QR": QR, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "SCN_H": SCN_H, "SCN_ROWS": SCN_ROWS,
          "BUILD_ID": BUILD_ID, "FP": fp, "HDR_R": hdr_r, "TOP": TOP, "Q4R": Q4R}
if ROWMAP: json.dump(rowmap, open(ROWMAP, "w"), ensure_ascii=False, indent=1)
print("built", OUT, BUILD_ID)
