# 川崎重工業 Kawasaki Heavy Industries（7012.T）個股模型 v0.2 — AI實體應用 Project（線 2a 工業機器人；另有航太、車輛、能源與船舶、油壓、動力運動）
# 用法：python3 physical_ai/khi/build_khi.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，結尾跑各項核對
# 會計年度：3 月決算，IFRS；FY2026＝2026-04-01～2027-03-31（公司稱 2026年度／2027年3月期）。
# 金額：十億日圓（¥B）；股數：百萬股；EPS、股價：日圓。每股數字一律為 2026-04-01 一拆五之後的口徑（與 2026-11-20 收盤同一口徑）。
# 結構：README、In、Hist、Q（分部實績與公司計畫）、PL（三情境：命題模組（機器人）→ 官方分部與子列 → 標準損益表 → 現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 多角化：機器人（實體 AI 分部）占營收不到一成，照建整家模型；比重寫在 README、Val 與「對帳」頁。
# 本模型適用 docs/plan/高不確定性預估工作原則.md；DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md（評價日 2026-09-30＝最近取得的資產負債表日）。
import sys, os, json, subprocess, shutil, hashlib, tempfile, statistics
import re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261225"
NAME = f"{DATE}_川崎重工個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
TS25 = "公司 2026年3月期 決算短信〔IFRS〕（連結）（2026-05-12）https://finance-frontend-pc-dist.west.edge.storage-yahoo.jp/disclosure/20260512/20260511523885.pdf"
TS24 = "公司 2025年3月期 決算概要（含連結財務諸表與分部資訊；2025-05-09）https://www.khi.co.jp/ir/pdf/sta_250509-1j.pdf"
PR25 = "公司 2025年度決算説明資料（2026-05-12）https://www.khi.co.jp/ir/pdf/pre_260512-1j.pdf"
TS2Q = "公司 2027年3月期 第2四半期（中間期）決算短信〔IFRS〕（連結）（2026-11-10）https://assets.minkabu.jp/news/article_media_content/urn:newsml:tdnet.info:20261109569857/140120261109569857.pdf"
PR2Q = "公司 2026年度第2四半期決算説明資料（2026-11-10；分部別通期見通し、機器人分野別、設備投資）https://www.khi.co.jp/ir/pdf/pre_261110-1j.pdf"
QA2Q = "公司 2026年度第2四半期決算説明會逐字稿（2026-11-10 舉行）https://www.khi.co.jp/ir/pdf/qa_261111-1j.pdf"
CBPR = "公司新聞稿：海外募集新株式與 2031、2033 年滿期歐元日圓建轉換社債發行條件（2026-07-14）https://www.khi.co.jp/pressrelease/news_260714-1.pdf"
KAB = "株探：川崎重工上期決算與通期預想修正（2026-11-10）https://s.kabutan.jp/news/k202611100011/"
GV30 = "公司 2030 年目標更新（2026-10-06 適時開示；媒體整理）https://www.gyokaidigest.com/disclosures/7012-tdnet-20261006-140120261005545703"
SAS = "stockanalysis.com Kawasaki Heavy Industries statistics（資料商；頁面報價日 2026-10-09）https://stockanalysis.com/quote/tyo/7012/statistics/"
SAI = "stockanalysis.com Kawasaki Heavy Industries financials（資料商；頁面 2026-11-29）https://stockanalysis.com/quote/tyo/7012/financials/"
SAP = "stockanalysis.com IHI 7013（頁面報價日 2026-10-15）https://stockanalysis.com/quote/tyo/7013/statistics/ 與三菱重工 7011（頁面報價日 2026-10-23）https://stockanalysis.com/quote/tyo/7011/statistics/"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
JGB10 = "日本財務省 國債金利情報 10 年：2026-11-02 2.817%（與本專案 Nabtesco、Fanuc、NSK、THK、SMC、不二越模型同一取值，跨模型一致；逾期）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整（立場：中立彙整，但來源為賣方或公司）"
SELL = "賣方分析師（立場：券商研究與交易關係）"
OWN = "本專案其他個股模型（立場：內部估計，不是市場共識）"
L2A = "physical_ai/lines/industrial_robot/dist/20261116_工業機器人單位經濟_v0.1.xlsx"

# ---------------- 線 2a 下游取數（以 ID 取數） ----------------
def line_vals():
    wb = openpyxl.load_workbook(os.path.join(ROOT, L2A), data_only=True); ws = wb["下游取數"]
    out = {}
    for r in range(1, ws.max_row + 1):
        k = ws.cell(r, 1).value
        if isinstance(k, str) and k.startswith("IR."):
            out[k] = (ws.cell(r, 5).value, r, ws.cell(r, 8).value)
    return out
LV = line_vals()
LSC = {"A": ("hi", "高"), "B": ("base", "基準"), "C": ("lo", "低")}

# ---------------- In 列 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源1, 來源2／說明, 來源誘因)
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

# 官方報告分部：(鍵, 日文名, 中文, FY2026 公司計畫營收, FY2026 公司計畫事業利益)
SEG = [("ae", "航空宇宙システム", "航太系統", 710.0, 68.0), ("rs", "車両", "鐵道車輛", 230.0, 10.0), ("es", "エネルギーソリューション＆マリン", "能源與船舶", 470.0, 75.0),
       ("pm", "精密機械・ロボット", "精密機械與機器人", 320.0, 33.0), ("ps", "パワースポーツ＆エンジン", "動力運動與引擎", 730.0, 30.0), ("ot", "その他", "其他", 100.0, 6.0)]
SEGN = {k: f"{n}（{z}）" for k, n, z, _r, _o in SEG}
SEGZ = {k: z for k, n, z, _r, _o in SEG}
# 營收列（PL 用）：(PL 鍵, 名稱, 公司計畫鍵, FY2026 計畫, 成長族（None＝命題模組）, 是否分 FY2027／之後兩段)
REVL = [("seg_ae", "航空宇宙システム", "guid_ae", 710.0, "gae", True), ("seg_rs", "車両", "guid_rs", 230.0, "grs", False), ("seg_es", "エネルギーソリューション＆マリン", "guid_es", 470.0, "ges", True),
        ("s_hydr", "油圧機器", "guid_hydr", 200.0, "ghy", True), ("s_robo", "ロボット（機器人）", "guid_robo", 120.0, None, True),
        ("seg_ps", "パワースポーツ＆エンジン", "guid_ps", 730.0, "gps", True), ("seg_ot", "その他", "guid_ot", 100.0, "got", False)]

sec("A. FY2026（2027年3月期）錨點：公司計畫（2026-11-10 修正；Interested-party）")
for pk, n, gk, v, _f, _t in REVL:
    inp(gk, f"公司計畫：FY2026 {n}營收" + ("（精密機械・ロボット子列）" if pk.startswith("s_") else "（報告分部）"), "¥B", None, v, None, "Interested-party",
        PR2Q + f"：通期見通し {n} 売上収益 {v*10:,.0f} 億日圓", "上期實績與前年同期見 Q 頁", CO)
inp("guid_rev", "公司計畫：FY2026 合併營收（売上収益）", "¥B", None, 2560.0, None, "Interested-party", TS2Q + "：通期 2,560,000 百萬日圓（+10.8%；未修正）", "上期 1,084.4、進度 42.4%", CO)
for k, n, z, _r, v in SEG:
    inp(f"guid_op_{k}", f"公司計畫：FY2026 {n}事業利益", "¥B", None, v, None, "Interested-party", PR2Q + f"：通期見通し {n} 事業利益 {v*10:,.0f} 億日圓", "", CO)
inp("guid_op_adj", "公司計畫：FY2026 事業利益調整額（全社費用與分部間消去）", "¥B", None, -37.0, None, "Interested-party", PR2Q + "：調整額 ▲370 億日圓（8 月 ▲360）", "", CO)
inp("guid_op", "公司計畫：FY2026 合併事業利益", "¥B", None, 185.0, None, "Interested-party", TS2Q + "：通期 185,000 百萬日圓（+27.5%；5 月 170,000、8 月 180,000）", "上期 73.9、進度 39.9%；公司說明下期偏重（航太）", CO)
inp("guid_pbt", "公司計畫：FY2026 稅前利益", "¥B", None, 161.0, None, "Interested-party", TS2Q + "：通期 161,000 百萬日圓（8 月 157,000）", "上期 56.8", CO)
inp("guid_ni", "公司計畫：FY2026 歸屬母公司淨利", "¥B", None, 118.0, None, "Interested-party", TS2Q + "：通期 118,000 百萬日圓（8 月 115,000）", "上期 30.9、進度 26.2%", CO)
inp("guid_eps", "公司計畫：FY2026 每股盈餘（決算短信；分割後）", "¥", None, 133.69, None, "Interested-party", TS2Q + "：133.69 日圓", "只作對照，不進模型；" + KAB + " 列 135.1（以期末股數計）；本模型 FY2026 EPS 以評價日股數計", CO)
inp("guid_da", "公司計畫：FY2026 折舊費", "¥B", None, 105.0, None, "Interested-party", PR2Q + "：減価償却費 1,050 億日圓（8 月 1,105）", "FY2025 實績 103.8；上期 53.4", CO)
inp("guid_cx", "公司計畫：FY2026 設備投資", "¥B", None, 170.0, None, "Interested-party", PR2Q + "：設備投資 1,700 億日圓", "FY2025 實績 143.3、FY2024 141.1（公司口徑）", CO)
inp("guid_fcf", "公司計畫：FY2026 自由現金流（營業＋投資活動現金流）", "¥B", None, 20.0, None, "Interested-party", QA2Q + "：フリーキャッシュフロー 200 億日圓黑字（本次起揭露）", "上期實績 −137.5（營業 −88.1、投資 −49.4）；FY2025 實績 12.0", CO)
inp("divd_fy26", "FY2026 每股股利（中間 20＋期末 20；公司預想，分割後）", "¥", None, 40.0, None, "Interested-party", TS2Q + "：年間 40 日圓", "FY2025 實績 171 日圓為分割前，換算 34.2", CO)
inp("gm_fy26", "FY2026 毛利率（毛利 ÷ 營收）", "%", 0.193, 0.198, 0.203, "Assumed",
    "公司未給毛利計畫；FY2025 19.68%、FY2024 20.27%、FY2026 上期 19.84%（" + TS2Q + "）", "只決定毛利與銷管費用的拆分；事業利益由分部利益加總，不受本列影響")
inp("eqo_fy26", "FY2026 持分法投資損益＋其他收支淨額（計入事業利益）", "¥B", 30.0, 38.0, 45.0, "Assumed",
    "上期實績 26.5（持分法 15.7＋其他收益 15.5 − 其他費用 4.6；含專利爭議和解金與美國關稅退還）；FY2025 全年 18.9（" + TS2Q + "；" + TS25 + "）", "只決定毛利、銷管與本列的拆分，不影響事業利益")
inp("nci_fc", "非支配股東損益（FY2026 起每年）", "¥B", 2.5, 5.0, 7.0, "Assumed", "FY2023 1.9、FY2024 2.3、FY2025 6.8；FY2026 上期 2.3（" + TS25 + "；" + TS2Q + "）", "公司未給計畫")
inp("dwc_fy26", "FY2026 營運資金增加", "¥B", 20.0, 44.0, 110.0, "Derived",
    "使模型 FY2026 FCFF 約等於公司 FCF 計畫 20＋稅後利息約 8：185×(1−26%)＋105 − 170 − 28 ≈ 44（" + QA2Q + "）", "高案＝營運資金比率 45% × 營收增量；上期營運資金實際由 1,091.6 增至 1,139.4")
inp("g_anc", "FY2026 實績相對公司計畫（營收、事業利益、淨利同比例）", "%", -0.03, 0.0, 0.03, "Assumed", "基準＝公司計畫（上期進度：營收 42.4%、事業利益 39.9%、淨利 26.2%；公司說明下期偏重）", "年度於 2027-03-31 結束，實績預計 2027-05 公布；低／高 ±3%")
inp("oneoff_pm", "FY2026 精密機械・ロボット事業利益中的一次性項目（機器人專利爭議和解金）", "¥B", 8.0, 10.0, 13.0, "Derived",
    "分部計畫 5 月 210 億 → 8 月 310 億日圓，上修 100 億日圓主要為和解金（" + PR2Q + "；" + QA2Q + "：上期事業利益 +166 億日圓含係爭和解金）", "和解金金額公司未單獨揭露（未找到）；FY2027 起的分部利益率起點扣除本列")

sec("B. 命題模組：機器人營收（對外）＝前一年 ×（分野別合計年增）；半導體向け＝自設成長；其餘分野＝全球工業機器人裝機年增（線 2a 下游取數）×（1＋份額與價格年變化）")
for y in range(2026, 2033):
    for s in SC:
        code, nm = LSC[s]
        v, row, src = LV[f"IR.inst.global.{y}.{code}"]
        inp(f"inst_fy{str(y)[2:]}_{s}", f"情境 {s}：全球工業機器人裝機（含協作）{y}（線 2a；{nm}情境）", "台", None, v, None, "Derived",
            f"{L2A} 下游取數!E{row}（ID IR.inst.global.{y}.{code}；線模型來源格 {src}）", "IFR 新裝機口徑、日曆年；本模型以日曆年對 3 月期會計年度（FY(t)＝t 年 4 月起，相差一季）；只取年增率")
inp("guid_semi", "公司計畫：FY2026 機器人分野別營收—半導體向け（含分部間）", "¥B", None, 54.5, None, "Interested-party", PR2Q + "：半導体 545 億日圓（FY2025 379；上期 263）", "", CO)
inp("guid_nsemi", "公司計畫：FY2026 機器人分野別營收—一般產機與車體組立・塗裝（含分部間）", "¥B", None, 74.5, None, "Interested-party", PR2Q + "：一般産機・その他 355＋車体組立・塗装 390 億日圓（FY2025 278＋368）", "", CO)
for s, v, lo, hi, note in (("A", 0.30, None, None, "樂觀：公司計畫機器人供給能力 FY2027 為 FY2026 的 1.5 倍、FY2029 為 2 倍（" + QA2Q + "；Interested-party），取其一部分"),
                           ("B", 0.15, -0.05, 0.30, "基準：FY2026 計畫 +44%（379 → 545 億日圓）之後放緩；半導體設備用機器人隨晶圓廠設備投資循環"),
                           ("C", -0.10, None, None, "保守：晶圓廠設備投資回落；FY2023 精密機械・ロボット分部虧損 19 億日圓即為半導體與中國下行年")):
    inp(f"gsemn_{s}", f"情境 {s}：機器人—半導體向け營收年增 FY2027", "%/年", lo, v, hi, "Assumed", note, "自設值：線 2a 無半導體設備用機器人變數；晶圓廠設備投資屬其他專案，本模型未讀")
for s, v, lo, hi in (("A", 0.12, None, None), ("B", 0.07, 0.03, 0.11), ("C", 0.02, None, None)):
    inp(f"gseml_{s}", f"情境 {s}：機器人—半導體向け營收年增 FY2028–FY2032", "%/年", lo, v, hi, "Assumed", "FY2024 348、FY2025 379 億日圓（+9%）、FY2026 計畫 545（" + PR25 + "；" + PR2Q + "）", "自設值，同上")
for s, v, lo, hi, note in (("A", 0.02, None, None, "樂觀：上期機器人受注 745 億日圓（前年同期 405）"),
                           ("B", 0.0, -0.03, 0.03, "基準：份額與價格持平；車體組立・塗裝 FY2024 418 → FY2025 368 億日圓"),
                           ("C", -0.03, None, None, "保守：中國國產品牌占中國裝機 55%（線 2a 下游取數 IR.share.china_domestic.2025）")):
    inp(f"shr_{s}", f"情境 {s}：機器人—非半導體分野份額＋價格年變化（FY2027–FY2032 每年）", "%/年", lo, v, hi, "Assumed", note, "與線模型無對應變數（線 2a 不給個別廠商份額）")
for s, v, lo, hi, note in (("A", 0.05, None, None, "樂觀：受注延續（JARA 訂單 ÷ 生產連續四季 > 1.1；線 2a 追蹤指標）"),
                           ("B", 0.0, -0.08, 0.08, "基準：無偏離"),
                           ("C", -0.10, None, None, "保守：汽車產線投資回落")):
    inp(f"rcyc_{s}", f"情境 {s}：FY2027 機器人非半導體分野相對線 2a 裝機年增的循環偏離（只作用於 FY2027）", "%", lo, v, hi, "Assumed", note,
        "自設值，與線模型不一致：線 2a 低情境沒有負成長年，本列補上單一公司的循環下行")
inp("robx", "機器人營收水準乘數（FY2027 起，三情境同動；反解與敏感度用）", "x", 0.7, 1.0, 1.3, "Assumed", "基準 1.00；±30% 檢驗機器人對目標價的影響", "不是預測，只用於顯示結論對機器人的依賴程度")

sec("C. 其他分部營收年增（FY2027 與 FY2028–FY2032 兩段；車両與その他不分段）")
GTXT = {
    "gaen": ("FY2027", "航空宇宙システム", (0.12, 0.08, 0.03), (0.02, 0.13), "FY2026 計畫 +15.7%；通期下修 100 億日圓為期ずれ、移到次年度；防衛營收 FY2025 4,297 → FY2026 計畫 5,140 億日圓；FY2025 受注 8,109 億日圓（" + PR2Q + "；" + QA2Q + "）"),
    "gael": ("FY2028–FY2032", "航空宇宙システム", (0.08, 0.05, 0.02), (0.02, 0.08), "787 月產由 8 架到 10 架、防衛預算；公司 10 月 6 日把 2030 年度防衛營收目標由 5,000–7,000 上調到 7,000–8,000 億日圓（" + GV30 + "；Interested-party），對 FY2026 計畫 5,140 的年複合約 +8% 至 +12%；防衛營收的分部拆分未找到，基準 5% 低於此"),
    "gesn": ("FY2027", "エネルギーソリューション＆マリン", (0.08, 0.05, 0.0), (0.0, 0.09), "FY2026 計畫 +8.4%；受注見通し 5,600 億日圓高於營收 4,700 億日圓（" + PR2Q + "）"),
    "gesl": ("FY2028–FY2032", "エネルギーソリューション＆マリン", (0.06, 0.04, 0.01), (0.01, 0.06), "燃氣渦輪、LPG／氨運搬船、液化氫；造船成長投資約 1,000 億日圓（FY2026–35 累計）"),
    "ghyn": ("FY2027", "油圧機器", (0.08, 0.03, -0.08), (-0.06, 0.08), "FY2026 計畫 +20.4%（中國建設機械市場回升；1,661 → 2,000 億日圓）"),
    "ghyl": ("FY2028–FY2032", "油圧機器", (0.04, 0.025, 0.0), (0.0, 0.04), "建設機械循環；無公司中期數字（未找到）"),
    "gpsn": ("FY2027", "パワースポーツ＆エンジン", (0.06, 0.03, -0.04), (-0.03, 0.06), "FY2026 計畫 +6.9%；上期先進國二輪批售 8.2 萬台（−2.1 萬台；美國品質問題與庫存調整）（" + QA2Q + "）"),
    "gpsl": ("FY2028–FY2032", "パワースポーツ＆エンジン", (0.04, 0.025, 0.0), (0.0, 0.04), "名目需求；無公司中期數字（未找到）"),
    "grs": ("FY2027–FY2032", "車両", (0.03, 0.01, -0.03), (-0.03, 0.03), "FY2026 計畫 −2.6%、受注見通し 1,300 億日圓低於營收 2,300 億日圓；紐約地鐵 R268（378 輛、約 2,250 億日圓）已受注"),
    "got": ("FY2027–FY2032", "その他", (0.02, 0.01, -0.02), (-0.02, 0.02), "FY2025 858 億日圓、FY2026 計畫 1,000 億日圓"),
}
for f, (yl, who, vs, rng, note) in GTXT.items():
    for s, v in zip(SC, vs):
        lo, hi = rng if s == "B" else (None, None)
        inp(f"{f}_{s}", f"情境 {s}：{who}營收年增 {yl}", "%/年", lo, v, hi, "Assumed", note if s == "B" else "A／C 以 B ± 約 2–10pt 設定", "")

sec("D. 損益結構（IFRS；分部事業利益 → 合併事業利益；毛利、銷管與持分法為拆分）")
MT = {"ae": ((0.120, 0.105, 0.085), (0.085, 0.120), "FY2023 −3.8%（PW1100G-JM 損失）、FY2024 9.8%、FY2025 10.2%、FY2026 計畫 9.6%"),
      "rs": ((0.060, 0.045, 0.030), (0.030, 0.060), "FY2023 1.9%、FY2024 3.8%、FY2025 3.7%、FY2026 計畫 4.3%"),
      "es": ((0.170, 0.155, 0.125), (0.120, 0.170), "FY2023 9.0%、FY2024 11.1%、FY2025 12.7%、FY2026 計畫 16.0%；公司表示利益率以 15% 以上為目標（" + QA2Q + "）"),
      "pm": ((0.110, 0.090, 0.055), (0.050, 0.110), "FY2023 −0.9%、FY2024 2.9%、FY2025 5.6%、FY2026 計畫 10.3%（扣和解金約 7.2%）"),
      "ps": ((0.075, 0.060, 0.040), (0.035, 0.080), "FY2023 8.1%、FY2024 7.9%、FY2025 3.3%（美國關稅）、FY2026 計畫 4.1%"),
      "ot": ((0.055, 0.045, 0.030), (0.030, 0.060), "FY2023 1.4%、FY2024 5.9%、FY2025 8.3%、FY2026 計畫 6.0%（含不動產出售益十數億日圓）")}
for k, (vs, rng, note) in MT.items():
    for s, v in zip(SC, vs):
        lo, hi = rng if s == "B" else (None, None)
        inp(f"mtgt_{k}_{s}", f"情境 {s}：{SEGN[k]}FY2032 事業利益率（FY2026 起點線性收斂）", "%", lo, v, hi, "Assumed",
            (note + "（分部利益率由 " + TS24 + "、" + TS25 + "、" + PR2Q + " 的分部營收與事業利益相除，Derived）") if s == "B" else "A／C 以歷史區間上下緣設定", "")
inp("adj_r", "事業利益調整額（全社費用與消去）÷ 合併營收（FY2027 起，負向）", "%", 0.011, 0.0145, 0.017, "Derived", "FY2026 計畫 37.0 ÷ 2,560 ＝ 1.45%；FY2023 1.17%、FY2024 1.20%、FY2025 1.09%（" + TS25 + "）", "FY2026 計畫含風險緩衝（公司說明）")
inp("madj", "FY2027 起各分部事業利益率額外調整（三情境同動；反解與敏感度用）", "pt", -0.01, 0.0, 0.01, "Assumed",
    "合併事業利益率：FY2023 2.5%、FY2024 6.7%、FY2025 6.3%、FY2026 計畫 7.2%；公司目標 FY2027 8%、2030 年 10% 以上（" + PR25 + "、" + GV30 + "；Interested-party）", "基準 0；±1pt；公司 2030 年度營收 3.3 兆日圓以上、事業利益 3,300 億日圓以上，模型情境 B 兩者都低於目標，達標時的目標價見 Sens 專案")
inp("sga_el", "銷管費用對營收的彈性（費用年增 ÷ 營收年增）", "x", 0.5, 0.8, 1.0, "Assumed", "銷管費用 FY2023 276.0、FY2024 307.0、FY2025 328.8（營收 +8.5% 時 +7.1%；" + TS25 + "）", "只決定毛利與銷管費用的拆分，不影響事業利益")
inp("eqo_fc", "持分法投資損益＋其他收支淨額（FY2027 起每年；計入事業利益）", "¥B", 15.0, 22.0, 30.0, "Assumed", "FY2023 10.0、FY2024 18.6、FY2025 18.9（" + TS24 + "；" + TS25 + "）", "只決定拆分，不影響事業利益")
inp("nonop", "金融損益淨額（FY2027 起；稅前利益 − 事業利益）", "¥B", -25.0, -17.0, -10.0, "Assumed",
    "FY2026 計畫隱含 −24.0（＝161 − 185，Derived；上期 −17.0，其中匯兌損 −6.8）；FY2025 +0.4（匯兌益 +18.9）、FY2024 −35.6（匯兌損 −16.0）；金融收支 FY2025 −11.7、其他 −6.7（" + PR25 + "）",
    "基準＝金融收支約 −11、其他約 −6、匯兌 0；有息負債 6,688 億日圓")
inp("tax_w", "有效稅率（FY2027 起；NOPAT 亦用）", "%", 0.22, 0.26, 0.31, "Assumed", "實績 FY2023 14.6%、FY2024 16.0%、FY2025 21.0%；FY2026 上期 41.6%；FY2026 計畫隱含約 23.6%（(161 − 118 − 5) ÷ 161，Derived）",
    "日本法定實效約 30.6%；持分法利益為稅後數字使有效稅率偏低；NOPAT 以同一稅率計（事業利益含持分法利益，略為保守）")

sec("E. 現金流與股東回饋")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2027 起）", "%", 0.040, 0.044, 0.048, "Derived", "FY2023 4.4%、FY2024 4.4%、FY2025 4.5%、FY2026 計畫 105 ÷ 2,560 ＝ 4.1%（" + TS25 + "；" + PR2Q + "）", "設備投資連年高於折舊，折舊率回到歷史水準（Assumed）")
inp("fc_cx", "資本支出 ÷ 營收（FY2027 起）", "%", 0.050, 0.062, 0.070, "Assumed", "公司口徑設備投資 FY2024 141.1（6.6%）、FY2025 143.3（6.2%）、FY2026 計畫 170（6.6%）（" + PR25 + "；" + PR2Q + "）",
    "2026-07 增資與轉換社債資金用於民航機與航空引擎增產、燃氣渦輪、機器人、造船；公司 FY2027–30 現金配置數字未能判讀（未找到）")
inp("fc_wc", "營運資金增加 ÷ 營收增量（FY2027 起）", "%", 0.30, 0.45, 0.60, "Derived", "營運資金（公司口徑）÷ 營收：FY2024 924.9 ÷ 2,129.3 ＝ 43%、FY2025 1,091.6 ÷ 2,311.3 ＝ 47%（" + PR25 + "）",
    "FY2025 增量比 (1,091.6 − 924.9) ÷ (2,311.3 − 2,129.3) ＝ 92%，高於平均比；現金循環天數 173 日（" + QA2Q + "）")
inp("pay_r", "配息率（FY2027 起；股利＝MAX(前一年股利, 配息率 × 歸屬母公司淨利)）", "%", 0.25, 0.30, 0.35, "Assumed", "FY2024 28.5%、FY2025 26.4%、FY2026 預想 30.4%（5 月短信）；公司方針以股東資本配當率（DOE）4% 為目安（" + PR2Q + "）", "只進收支關卡，不進 DCF")

sec("F. 估值輸入（評價日 2026-09-30＝最近取得的資產負債表日；目標時點＝股價日＋12 個月，見 tp_date）")
inp("px", "股價（2026-11-20 收盤；分割後口徑）", "¥", None, 1529.0, None, "Verified", YCL + "：7012.T 2026-11-20 收盤 1,529",
    "未還原股利。2026-04-01 一拆五已生效，收盤檔的 .splits.txt 無 7012.T 記錄（視窗內無分割）；資料商頁面 2026-10-09 報價 2,278；2026-11-10 決算後至 11-20 由 1,963 跌到 1,529")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("split_r", "股票分割比例（2026-04-01 生效，1 股拆 5 股）", "x", None, 5.0, None, "Verified", TS25 + "：基準日 2026-03-31、效力發生日 2026-04-01；發行股數 167,921,800 → 839,609,000 股", "只用於把 FY2023 分割前 EPS 換成分割後口徑")
inp("sh_iss", "已發行股數（含自己株式；2026-09-30）", "百萬股", None, 876.959, None, "Verified", TS2Q + "：876,959,000 股（2026-07-22 海外募集增發 37,350,000 股，" + CBPR + "）", "")
inp("sh_trs", "自己株式（2026-09-30）", "百萬股", None, 3.413808, None, "Verified", TS2Q + "：3,413,808 股", "")
inp("cb_sh", "轉換社債潛在股數（全數以當初轉換價額轉換）", "百萬股", None, "=50000/3913+50000/3783", None, "Derived", CBPR + "：2031 年滿期 500 億日圓、轉換價額 3,913 日圓；2033 年滿期 500 億日圓、3,783 日圓；潛在股數比率 2.97%", "轉換價額約為 12 月 23 日收盤的兩倍")
inp("cb_debt", "轉換社債的負債部分（已含在有息負債內；發行額 101.0 − 資本部分 18.0）", "¥B", None, "=101.0-17.997", None, "Derived", TS2Q + "：社債發行收入 101,000、資本變動表「轉換社債型新株予約権付社債の発行」17,997 百萬日圓", "只在轉換計入比例 > 0 時自負債扣除")
inp("cb_dil", "轉換社債轉換計入比例（基準 0＝視為負債；高案 1＝全數轉換）", "x", None, 0.0, 1.0, "Assumed", "轉換價額 3,913／3,783 日圓，12 月 23 日收盤 1,943 日圓的約兩倍，價外；DCF 標準規格第 3 節：庫藏股法下淨股數為 0", "高案：股數加潛在股數、負債減負債部分")
inp("sh_v", "評價日股數（已發行 − 自己株式 ＋ 轉換計入）", "百萬股", None, "=sh_iss-sh_trs+cb_dil*cb_sh", None, "Derived", "DCF 標準規格第 3 節；希薄化後 EPS 與基本 EPS 相差 0.02 日圓（" + TS2Q + "）", "")
inp("bv_v", "歸屬母公司所有者權益（2026-09-30）", "¥B", None, 1004.858, None, "Verified", TS2Q + "：1,004,858 百萬日圓（比率 30.0%）", "只用於現價 ÷ 每股淨資產對照")
inp("cash_v", "現金及約當現金（2026-09-30）", "¥B", None, 87.648, None, "Verified", TS2Q + "：87,648 百萬日圓", "")
inp("debt_v", "有息負債（公司口徑；2026-09-30）", "¥B", None, 668.8, None, "Verified", QA2Q + "：有利子負債 6,688 億日圓、Net D/E 0.56 倍（2026-03-31 為 6,061）", "財務狀態表「社債、借入金及びその他の金融負債」流動 481.5＋非流動 404.4 ＝ 885.9，差額 217.1 含租賃負債與其他金融負債")
inp("lease_v", "租賃負債代理（公司口徑有息負債之外）", "¥B", 0.0, 70.0, 217.0, "Assumed", "租賃負債餘額未單列（未找到）；FY2025 租賃負債償還支出 18.3（" + TS25 + "）；上限＝885.9 − 668.8 ＝ 217.1", "基準約為年償還額的 4 倍；區間寬")
inp("dlike_v", "類債：返金負債 83.4（PW1100G-JM 等）＋退職給付負債 50.6（2026-03-31）", "¥B", None, "=83.368+50.6", None, "Verified", TS25 + "：返金負債 83,368、退職給付に係る負債 50,600 百萬日圓", "2026-09-30 數字未找到")
inp("dlike_k", "類債計入比例（稅後）", "x", 0.0, 0.7, 1.0, "Assumed", "基準 0.7＝扣稅盾約三成；返金負債的一部分會經營運資金回沖，可能重複計算", "低案 0＝不計")
inp("inv_v", "其他金融資產（非流動；2026-03-31 帳面）", "¥B", None, 79.018, None, "Verified", TS25 + "：その他の金融資産（非流動）79,018 百萬日圓", "內容（投資有價證券、保證金等）未找到；持分法投資 141.3 的利益已在事業利益內，不另加")
inp('inv_k', '其他金融資產計入比例', 'x', 0.0, 0.0, 1.0, 'Assumed', '基準 0：個股DCF標準規格第 3a 節「組成不明的其他金融資產不計」；帳面 790 億日圓，內容（投資有價證券、保證金等）未找到', '高案 1＝全額計入（目標價約高 90 日圓）；v0.1 計一半，與規格不符', '')
inp("mi_v", "非支配股東權益（2026-09-30）", "¥B", None, 68.812, None, "Verified", TS2Q + "：68,812 百萬日圓", "帳面值，未調整為市值")
inp("stub_frac", "Stub 期（2026-09-30 → FY2026 年底 2027-03-31）年數", "年", None, "=(DATE(2027,3,31)-DATE(2026,9,30))/365", None, "Derived", "", "只用於折現年數")
inp("stub_fcf", "Stub 期（2026-10 至 2027-03）自由現金流＝公司 FY2026 FCF 計畫 20 − 上期實績 −137.5", "¥B", 80.0, 157.5, 180.0, "Derived", QA2Q + "：通期 FCF 200 億日圓黑字；上期 フリーCF −1,375 億日圓",
    "上期營運資金季節性增加（存貨 8,222 → 9,233 億日圓），下期回收；低案＝計畫未達；公司 FCF 為付息後口徑，與 FCFF 的差（稅後利息約 4）未調整", CO)
inp("rf", "無風險利率（日本 10 年期國債）", "%", None, 0.02817, None, "Verified", JGB10, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "日本國家風險溢酬", "%", None, 0.0091, None, "Verified", "Damodaran 國家風險溢酬（2026-01-05）：日本 0.91%（與本專案日本個股同值）", "")
inp("beta", "β（川崎重工、IHI、三菱重工 5 年 β，Blume 調整後中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*0.95+0.33,0.67*0.92+0.33,0.67*0.38+0.33)", "=E{r}+0.3", "Derived",
    SAS + "：川崎重工 5 年 β 0.95；" + SAP + "：IHI 0.92、三菱重工 0.38", "Blume 0.67β＋0.33；敏感度 ±0.3（Assumed）")
inp("kd", "稅前負債成本", "%", None, "=rf+0.005", None, "Assumed", "rf ＋ 0.5pt；FY2025 利息支付 13.9 ÷ 有息負債約 650 ＝ 2.1%（" + TS25 + "），取較保守", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt；公司稅後 ROIC FY2025 9.0%、FY2026 見通し 8.9%（" + PR2Q + "）", "")
inp("wacc_adj", "WACC 調整（基準 0；Sens 用 −1pt／+2pt）", "pt", -0.01, 0.0, 0.02, "Assumed", "檢驗結論對折現率的依賴", "")
inp("dps_tgt", "評價日到目標時點之每股股利（FY2026 中間 20＋期末 20＋FY2027 中間約 20）", "¥", None, "=divd_fy26*1.5", None, "Assumed", TS2Q + "：中間 20（2026-12 支付）、期末 20（2027-06 支付）", "加上 FY2027 中間股利約 20（假設與 FY2026 相同；2027 年 12 月初支付，早於目標時點）；v0.1 未計")
inp("t_tgt", "評價日到目標時點（年）", "年", None, "=(tp_date-DATE(2026,9,30))/365", None, "Derived", "2026-09-30 → 目標價時點（tp_date）", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業前瞻 P/E）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺川崎重工對同業的歷史前瞻 P/E 比值；重工同業無同日報價與同口徑 EPS）", "第 10 節第 18 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("G. 同業前瞻 P/E（2026-11-20 收盤 ÷ 該同業在本專案個股模型 README 所列情境 B 次年度 EPS；每週換價為最新收盤）")
# 不二越 2026-11-27 一拆五：錨點收盤改寫 899（＝4,495÷5），px_inputs.json 的 anchor_close 同步為 899，分母用分割後 EPS（v0.2 更正；v0.1 分子已換成分割後收盤、分母仍為分割前 421）
PEERS = [("pe_fanuc", "Fanuc 6954（機器人、CNC）", 5047.0, 287.8, "physical_ai/fanuc/README.md「FY2027 情境 B … EPS 287.8」（3 月期，FY2027＝2028 年 3 月期）"),
         ("pe_nab", "Nabtesco 6268（精密減速機、油壓）", 3105.0, 226.8, "physical_ai/nabtesco/README.md 營收分部表 EPS FY2027 226.8（12 月期）"),
         ("pe_nachi", "不二越 6474（機器人、油壓、軸承；一拆五後口徑）", 899.0, 84.1, "physical_ai/nachi/README.md（v0.2）EPS FY2027 84.1（11 月期；2026-11-27 一拆五後口徑）"),
         ("pe_daifuku", "Daifuku 6383（物流與半導體搬運）", 4129.0, 279.3, "physical_ai/daifuku/README.md EPS FY2027 279.3（12 月期）"),
         ("pe_nsk", "NSK 6471（軸承）", 892.5, 79.5, "physical_ai/nsk/README.md（v0.2）標準損益表 持續營業 EPS FY2027 79.5（3 月期，FY2027＝2028 年 3 月期）"),
         ("pe_thk", "THK 6481（線性導軌）", 4249.0, 418.5, "physical_ai/thk/README.md（v0.2）持續營業 EPS FY2027 418.5（12 月期）"),
         ("pe_nidec", "Nidec 6594（馬達）", 1644.0, 124.0, "physical_ai/nidec/README.md EPS FY2028 124（該模型稱呼 FY2028＝2028 年 3 月期，與他家 FY2027 同期間）"),
         ("pe_smc", "SMC 6273（氣動元件）", 55300.0, 3971.5, "physical_ai/smc/README.md EPS FY2027 3971.5（3 月期，FY2027＝2028 年 3 月期）")]
for k, lab, p, e, src in PEERS:
    inp(k, f"前瞻 P/E：{lab}", "x", None, f"={p}/{e}", None, "Derived", f"2026-11-20 收盤 {p:,.2f}（{YCL}）÷ 模型情境 B EPS {e:,.2f}（{src}）",
        "分母口徑：本專案模型情境 B EPS（同口徑；不是賣方共識）；會計口徑：日本基準或 IFRS（P/E 為股權口徑）", OWN)
PSYM = {"pe_fanuc": "6954.T", "pe_nab": "6268.T", "pe_nachi": "6474.T", "pe_daifuku": "6383.T", "pe_nsk": "6471.T", "pe_thk": "6481.T", "pe_nidec": "6594.T", "pe_smc": "6273.T"}
def live(sym, anchor):
    """敏感度低／高用的最新收盤（build_with_px.py 提供；沒有就用錨點）。基準值由換價掛鉤更新，兩邊同一天。"""
    f = os.environ.get("WEEKLY_PX_FILE")
    if not f or not os.path.exists(f): return anchor
    import csv
    return next((float(x["close"]) for x in csv.DictReader(open(f, encoding="utf-8")) if x["symbol"] == sym), anchor)
PEVK = {k: live(PSYM[k], p) / e for k, _l, p, e, _s in PEERS}; PEV = list(PEVK.values())
PELAB = {k: l.split(" ")[0] for k, l, *_ in PEERS}
PE_MED = statistics.median(PEV)
inp("pe_med", "機械與機器人同業前瞻 P/E 中位數（8 家；以分部利益比重進 Comparable）", "x", round(min(PEV), 2), "=MEDIAN(" + ",".join(k for k, *_ in PEERS) + ")", round(max(PEV), 2), "Derived",
    "8 家中位數（本專案已有模型的日本機械與機器人同業）。三菱重工、IHI 另列於 H 節（重工同業）；未納入：安川電機 6506（其模型 README 未列 EPS）、Keyence（感測器）、哈默納科（離群）",
    f"低＝同業最低（{PELAB[min(PEVK, key=PEVK.get)]}）；高＝同業最高（{PELAB[max(PEVK, key=PEVK.get)]}），跟著每週換價；少於約 8 家不做迴歸；v0.1 只用本列，但這 8 家對應的分部只占利益約四分之一")
inp("pe_self", "川崎重工現行前瞻 P/E（現價 ÷ FY2026 公司計畫淨利 ÷ 評價日股數）", "x", None, "=px/(guid_ni/sh_v*1000)", None, "Derived", "現價 ÷ 135.1；資料商 2026-10-09 頁面前瞻 P/E 15.44（價 2,278，賣方 NTM）", "只作對照，不進模型", DV)
inp("cons_tp", "賣方平均目標價（14 位；資料商 2026-10-09 頁面，第 2 季決算前）", "¥", None, 3614.0, None, "Interested-party", SAS + "：3,614.29、共識 Buy（14 位分析師）", "只作對照，不進模型；財報前，只作歷史對照", SELL)


sec("H. 重工同業與分部利益加權倍數（v0.2 新增：航太、能源與船舶、車輛占利益約七成，主要同業是三菱重工與 IHI，不是機器人與軸承）")
inp('pe_ihi', '前瞻 P/E：IHI 7013（航空引擎、防衛、能源；重工同業）', 'x', None, '=17.04*2181/2375.5', None, 'Derived', '7013.T 2026-11-20 收盤 2181 ÷ 隱含前瞻 EPS；頁面日後的收盤核對：2,375.5（2026-12-17，https://noirinvestor.substack.com/p/japan-set-a-record-66-trillion-defense）÷ 隱含前瞻 EPS 139.4（10 月 15 日頁面前瞻 P/E 17.04 × 股價 2,375.5，https://stockanalysis.com/quote/tyo/7013/statistics/）', '頁面價與 12 月 17 日收盤剛好相同；假設 10 月以後共識 EPS 不變。12 月 17 日 IHI 因航空引擎零件檢驗不當、品質管理認證被暫停（https://gazewire.com/economy/capital-markets/ihi-shares-drop-3-8-after-quality-certification-suspension-at-aero-engine-plant），財務影響未公布，EPS 可能下修', '資料商彙整（立場：中立彙整，但來源為賣方或公司）')
inp('pe_mhi', '前瞻 P/E：三菱重工 7011（防衛、燃氣渦輪、核能；重工同業）', 'x', None, '=29.38*2722/3614', None, 'Derived', '7011.T 2026-11-20 收盤 2722 ÷ 隱含前瞻 EPS；頁面日後的收盤核對：3,089（2026-12-17，https://noirinvestor.substack.com/p/japan-set-a-record-66-trillion-defense）÷ 隱含前瞻 EPS 123.0（10 月 23 日頁面前瞻 P/E 29.38、股價 3,614，https://stockanalysis.com/quote/tyo/7011/statistics/）', '假設共識 EPS 不變；只進高案與 Sens。10 月報價是 29.4 倍', '資料商彙整（立場：中立彙整，但來源為賣方或公司）')
def _live(sym, anchor):
    """敏感度高案用的最新收盤（build_with_px.py 以 WEEKLY_PX_FILE 傳入；沒有就用 2026-11-20 錨點）。"""
    f = os.environ.get("WEEKLY_PX_FILE")
    if not f or not os.path.exists(f): return anchor
    import csv as _c
    return next((float(r["close"]) for r in _c.DictReader(open(f, encoding="utf-8")) if r["symbol"] == sym), anchor)
HVY_HI = round((17.04 * _live("7013.T", 2181) / 2375.5 + 29.38 * _live("7011.T", 2722) / 3614) / 2, 1)
inp('pe_hvy', '重工同業前瞻 P/E（進 Comparable，套在航太＋能源與船舶＋車輛的利益比重）', 'x', 14.5, '=pe_ihi', HVY_HI, 'Analogy', '類比對象：IHI。理由：(1) 十月近乎同期的資料商報價，市場給川崎重工 15.4 倍，接近 IHI 17.0 倍，遠低於三菱重工 29.4 倍；用兩家平均等於假設相對估值一年內上調約一半，沒有證據；(2) 川崎重工的利益率與自由現金流也明顯弱於三菱重工', '只有兩家、差距大，不能取中位數；高＝兩家平均（最新收盤）；低＝川崎重工自身現行前瞻倍數附近；十月報價平均 23.2 倍與只用三菱重工另列 Sens', '')
inp("w_hvy", "重工類分部（航太系統、能源與船舶、車輛）占利益比重", "x", 0.0, 0.74, 1.0, "Derived", "情境 B FY2027 六分部事業利益：航太 34%＋能源與船舶 36%＋車輛 4%（PL 頁；Val 頁列出）", "低＝0：只用機械與機器人同業（v0.1 做法）；高＝1：只用重工同業")
inp("pe_mix", "Comparable 採用倍數（分部利益加權）", "x", None, "=w_hvy*pe_hvy+(1-w_hvy)*pe_med", None, "Derived", "重工同業 × 比重＋機械與機器人同業中位數 ×（1 − 比重）", "")
inp("ntm_w", "目標時點起算 12 個月中屬 FY2027（到 2028-03-31）的比例", "x", None, "=(DATE(2028,3,31)-tp_date)/365", None, "Derived", "個股模型原則第 26 條：目標價是 12 個月後的價格，前瞻倍數乘目標時點起算的 12 個月 EPS", "v0.1 乘 FY2027 EPS，少算約 0.7 年")
inp('oneoff_ps', 'FY2026 動力運動與引擎事業利益中的一次性項目（美國 IEEPA 關稅退還）', '¥B', 0.0, 9.3, None, 'Interested-party', '公司 2026年度第2四半期決算説明會逐字稿 https://www.khi.co.jp/ir/pdf/qa_261111-1j.pdf p.9：動力運動與引擎分部 IEEPA 關稅退還 93 億日圓', '退還的是以前年度多繳的關稅，FY2027 不會重複是假設（Assumed）；公司維持該分部全年 300 億日圓，把退還當風險緩衝（逐字稿 p.48、p.51），故低案 0（不扣）是真實可能；FY2027 起的分部利益率起點扣除本列', '發行公司（立場：自家業績與前景）')
inp('oneoff_ae', 'FY2026 航太系統事業利益中的一次性損失（航空引擎應收債權評價損；加回）', '¥B', 0.0, 2.0, None, 'Interested-party', '公司 2026年度第2四半期決算説明會逐字稿 https://www.khi.co.jp/ir/pdf/qa_261111-1j.pdf p.17、p.45：航太全年下修 40 億日圓，一半是債權評價損、一半是營收遞延；評價損 20 億日圓，公司稱一過性損失', '與扣除一次性利得同一做法：FY2027 起的分部利益率起點加回本列，FY2026 計畫不改；不會重複發生是假設（Assumed）；低＝0：不加回', '發行公司（立場：自家業績與前景）')


def nu(t):
    """含「未找到」的說明文字不放網址（HTML 自含，網址見 Sources 頁）。"""
    return re.sub(r"https?://[^\s；）)、]+", "（網址見 Sources 頁）", t) if isinstance(t, str) and "未找到" in t else t


FAM = ([(f"inst_fy{str(y)[2:]}", f"全球工業機器人裝機 {y}（線 2a；A＝高、B＝基準、C＝低）") for y in range(2026, 2033)] +
       [("gsemn", "機器人—半導體向け營收年增 FY2027"), ("gseml", "機器人—半導體向け營收年增 FY2028–FY2032"), ("shr", "機器人—非半導體分野份額＋價格年變化"), ("rcyc", "FY2027 機器人非半導體分野循環偏離")] +
       [(f, f"{who}營收年增 {yl}") for f, (yl, who, _v, _r, _n) in GTXT.items()] +
       [(f"mtgt_{k}", f"{SEGN[k]}FY2032 事業利益率") for k in MT])


def build(path, ov=None, sens=None, rev=None, bid="{BID}"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額 ¥B、股數百萬股、EPS 與股價日圓"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未找到」。每股數字為 2026-04-01 一拆五後口徑"
    hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源1", "來源2／說明", "來源誘因"])
    r = 4; KR = {}
    for row in ROWS:
        if row[0] == "sec":
            IN.cell(r, 1, row[1]).font = BOLD; r += 1; continue
        k, lab, u, lo, b, hi, tag, s1, s2, inc = row
        if k in ov: b = ov[k]
        IN.cell(r, 1, k); IN.cell(r, 2, lab); IN.cell(r, 3, u)
        for col, v in ((4, lo), (5, b), (6, hi)):
            if v is None: continue
            if isinstance(v, str): v = v.replace("{r}", str(r))
            c = IN.cell(r, col, v)
            if col == 5: c.font = BLUE
        IN.cell(r, 7, tag); IN.cell(r, 8, nu(s1)); IN.cell(r, 9, nu(s2)); IN.cell(r, 10, nu(inc))
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    for f, lab in FAM:
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}")
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 56; IN.column_dimensions["H"].width = 60

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（年度；¥B；3 月期，IFRS）。FY2023＝2024年3月期、FY2024＝2025年3月期、FY2025＝2026年3月期。公式只引用本頁（定義名稱 h_*）；事業利益＝毛利 − 銷管費用 ＋ 持分法投資損益 ＋ 其他收支淨額（公司口徑）。EPS 為 2026-04-01 一拆五後口徑"
    hdr(H, 2, ["項目", "FY2023（2024年3月期）", "FY2024（2025年3月期）", "FY2025（2026年3月期）", "標記", "來源"])
    NA = "未找到"
    S3 = TS24 + "（FY2023、FY2024）；" + TS25 + "（FY2025）"
    HR = [("h_rev", "營收（売上収益）", 1849.287, 2129.321, 2311.267, "Verified", S3),
          ("h_cogs", "營業成本（売上原価）", 1537.050, 1697.784, 1856.349, "Verified", S3),
          ("h_gp", "毛利", "=B3-B4", "=C3-C4", "=D3-D4", "Derived", "營收 − 營業成本"),
          ("h_sga", "銷售及管理費用", 276.044, 306.963, 328.759, "Verified", S3),
          ("h_eqo", "持分法投資損益＋其他收益 − 其他費用", "=11.358+5.704-7.053", "=23.174+3.098-7.722", "=24.141+6.435-11.631", "Derived", "持分法 11,358／23,174／24,141；其他收益 5,704／3,098／6,435；其他費用 7,053／7,722／11,631 百萬日圓（" + S3 + "）"),
          ("h_op", "事業利益（公司口徑的營業利益）", "=B5-B6+B7", "=C5-C6+C7", "=D5-D6+D7", "Derived", "毛利 − 銷管 ＋ 持分法與其他收支；與決算短信 46,201／143,123／145,103 百萬日圓相符（差 0.001 為捨入）"),
          ("h_pbt", "稅前利益", 31.980, 107.518, 145.530, "Verified", S3),
          ("h_nonop", "金融損益淨額（稅前利益 − 事業利益）", "=B9-B8", "=C9-C8", "=D9-D8", "Derived", "FY2024 含匯兌損 16.0、FY2025 含匯兌益 18.9（" + PR25 + "）"),
          ("h_tax", "所得稅", 4.670, 17.190, 30.602, "Verified", S3),
          ("h_nci", "非支配股東損益", 1.932, 2.326, 6.769, "Verified", S3),
          ("h_ni", "歸屬母公司淨利", 25.377, 88.001, 108.157, "Verified", S3),
          ("h_eps", "基本 EPS（日圓；分割後口徑）", "=151.51/split_r", 105.08, 129.41, "Verified", "FY2024、FY2025 為決算短信分割後表示值（" + TS25 + "）；FY2023 為分割前 151.51 ÷ 5（" + TS24 + "；Derived）"),
          ("h_da", "折舊攤銷", 80.982, 93.431, 103.816, "Verified", S3),
          ("h_cx", "資本支出（現金流量表：有形固定資產＋無形資產取得支出）", "=80.063+16.480", "=98.682+14.962", "=95.983+21.802", "Verified", S3 + "；公司口徑設備投資 FY2024 141.1、FY2025 143.3"),
          ] + [(f"h_seg_{k}", f"{n} 營收（對外）", a, b_, c_, "Verified", "分部資訊（百萬日圓）：" + S3)
               for (k, n, _z, _r, _o), (a, b_, c_) in zip(SEG, ((396.188, 567.838, 613.691), (195.940, 222.306, 236.203), (353.248, 398.138, 433.574), (227.935, 241.503, 259.146), (592.421, 609.357, 682.812), (83.552, 90.177, 85.839)))] \
            + [(f"h_op_{k}", f"{n} 事業利益", a, b_, c_, "Verified", "分部資訊（百萬日圓）：" + S3)
               for (k, n, _z, _r, _o), (a, b_, c_) in zip(SEG, ((-15.004, 55.826, 62.484), (3.752, 8.408, 8.683), (31.911, 44.285, 55.016), (-1.947, 7.045, 14.391), (48.071, 47.884, 22.750), (1.140, 5.283, 7.084)))] \
            + [("h_robo", "ロボット（機器人）營收（對外；精密機械・ロボット子列）", NA, 94.6, 92.9, "Verified", PR25 + "：ロボット売上収益 946／929 億日圓（億日圓精度；FY2023 未找到）"),
               ("h_semi", "機器人分野別營收—半導體向け（含分部間）", NA, 34.8, 37.9, "Verified", PR25 + "：348／379 億日圓"),
               ("h_nsemi", "機器人分野別營收—一般產機與車體組立・塗裝（含分部間）", NA, "=27.4+41.8", "=27.8+36.8", "Verified", PR25 + "：一般産機・その他 274／278、車体組立・塗装 418／368 億日圓")]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, nu(src))
        dn(k + "_23", f"Hist!$B${i}"); dn(k + "_24", f"Hist!$C${i}"); dn(k + "_25", f"Hist!$D${i}")
    hx = 3 + len(HR) + 1
    H.cell(hx, 1, "FY2022（2023年3月期）對照：營收／歸屬母公司淨利（只用於 FY2023 年增率）")
    H.cell(hx, 2, 1725.609).font = BLUE; H.cell(hx, 3, 53.029).font = BLUE; H.cell(hx, 5, "Verified"); H.cell(hx, 6, SAI + "（資料商轉錄公司財報）")
    dn("h_rev_22", f"Hist!$B${hx}"); dn("h_ni_22", f"Hist!$C${hx}")
    H.column_dimensions["A"].width = 50

    # ---------------- Q（官方分部與子列：實績與公司計畫） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 官方報告分部（六個）與精密機械・ロボット子列：FY2025 實績、上期（4–9 月）FY2025、上期 FY2026 實績與 FY2026 公司計畫（¥B；公司 2026年度第 2 四半期決算短信與決算説明資料）"
    hdr(Q, 2, ["項目", "FY2025 實績", "上期 FY2025", "上期 FY2026", "FY2026 公司計畫", "標記", "來源", "來源誘因"])
    QD = [("航空宇宙システム 營收", 613.691, 242.569, 282.638, 710.0), ("車両 營收", 236.203, 119.387, 109.943, 230.0), ("エネルギーソリューション＆マリン 營收", 433.574, 187.313, 185.245, 470.0),
          ("精密機械・ロボット 營收", 259.146, 117.012, 146.885, 320.0), ("子列：油圧機器", "=B6-B8", "=C6-C8", "=D6-D8", 200.0), ("子列：ロボット（機器人）", 92.9, 38.2, 50.5, 120.0),
          ("パワースポーツ＆エンジン 營收", 682.812, 292.791, 318.942, 730.0), ("その他 營收", 85.839, 37.180, 40.764, 100.0), ("合併營收", 2311.267, 996.254, 1084.419, 2560.0)]
    for i, row in enumerate(QD, 3):
        Q.cell(i, 1, row[0])
        for j, v in enumerate(row[1:]):
            c = Q.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
        Q.cell(i, 6, "Interested-party"); Q.cell(i, 7, TS2Q + "；" + PR2Q + "（實績欄為公司財報數字，計畫欄為公司計畫）"); Q.cell(i, 8, CO)
    Q.cell(7, 6, "Derived"); Q.cell(7, 7, "實績欄＝分部營收 − 機器人營收（公司揭露油圧機器 FY2025 1,661、上期 787／963 億日圓；億日圓捨入差在此列吸收）；計畫欄 2,000 億日圓為公司計畫")
    q = 3 + len(QD)
    Q.cell(q, 1, "檢查：分部合計 − 合併營收（應為 0）")
    for c in "BCDE": Q[f"{c}{q}"] = f"=ROUND({c}3+{c}4+{c}5+{c}6+{c}9+{c}10-{c}11,2)"
    Q.cell(q, 6, "Derived"); Q.cell(q, 7, "六分部 − 合併；±0.003 為百萬日圓捨入"); q += 1
    Q.cell(q, 1, "檢查：精密機械・ロボット子列合計 − 分部（應為 0）")
    for c in "BCDE": Q[f"{c}{q}"] = f"=ROUND({c}7+{c}8-{c}6,6)"
    Q.cell(q, 6, "Derived"); Q.cell(q, 7, "油圧機器＋機器人 − 分部"); q += 1
    QO = [("航空宇宙システム 事業利益", 62.484, 10.137, 10.036, 68.0), ("車両 事業利益", 8.683, 4.994, 3.421, 10.0), ("エネルギーソリューション＆マリン 事業利益", 55.016, 19.948, 30.596, 75.0),
          ("精密機械・ロボット 事業利益", 14.391, 4.267, 20.898, 33.0), ("パワースポーツ＆エンジン 事業利益", 22.750, 4.832, 15.539, 30.0), ("その他 事業利益", 7.084, 1.716, 3.373, 6.0),
          ("調整額", -25.308, -10.183, -9.998, -37.0), ("合併事業利益", 145.103, 35.713, 73.866, 185.0), ("稅前利益", 145.530, 35.374, 56.784, 161.0), ("歸屬母公司淨利", 108.157, 22.089, 30.922, 118.0),
          ("受注高（合計）", 2739.1, None, 1041.2, 2490.0), ("機器人受注高", 105.3, 40.5, 74.5, 120.0),
          ("機器人分野別營收—半導體向け（含分部間）", 37.9, 18.3, 26.3, 54.5), ("機器人分野別營收—一般產機・その他（含分部間）", 27.8, 10.9, 14.7, 35.5), ("機器人分野別營收—車體組立・塗裝（含分部間）", 36.8, 13.3, 15.3, 39.0),
          ("機器人占合併營收", "=B8/B11", "=C8/C11", "=D8/D11", "=E8/E11")]
    for row in QO:
        Q.cell(q, 1, row[0])
        for j, v in enumerate(row[1:]):
            if v is None: Q.cell(q, 2 + j, "未找到"); continue
            c = Q.cell(q, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
            else: c.number_format = "0.0%"
        if row[0].startswith("機器人占"): Q.cell(q, 6, "Derived"); Q.cell(q, 7, "機器人營收（對外）÷ 合併營收")
        else: Q.cell(q, 6, "Interested-party"); Q.cell(q, 7, TS2Q + "；" + PR2Q); Q.cell(q, 8, CO)
        q += 1
    Q.cell(q, 1, "註：FY2026 上期事業利益 738 億日圓（前年同期 357）含機器人專利爭議和解金（精密機械・ロボット）與美國 IEEPA 關稅退還 93 億日圓（パワースポーツ＆エンジン）；金融損益 −170 億日圓，其中匯兌損 −68。公司計畫匯率：美元 150、歐元 180 日圓；損益影響外幣量 29.6 億美元（美元每變動 1 日圓影響事業利益約 30 億日圓）。上期自由現金流 −1,375 億日圓，公司通期計畫 +200 億日圓")
    Q.column_dimensions["A"].width = 50

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：命題模組（機器人＝半導體向け自設成長＋其餘分野線 2a 全球裝機年增 × 份額與價格）→ 六個官方分部與精密機械・ロボット子列 → 標準損益表（IFRS；營業利益＝公司口徑事業利益）→ 現金流（¥B；FY2023–FY2025 實績（3 月期）、FY2026 公司計畫 ×(1＋實績偏離)、FY2027 起模型）"
    PR = {}
    rr = 3
    KEYS = ["seg_ae", "seg_rs", "seg_es", "s_hydr", "s_robo", "seg_pm", "seg_ps", "seg_ot",
            "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "sga", "eqo", "opex", "op", "opm"] + [f"op_{k}" for k, *_ in SEG] + ["op_adj",
            "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig", "da", "cx", "dwc", "fcff", "div", "fcfad", "instg", "f_semi", "f_nsemi", "f_tot", "robsh", "robop"]
    LAB = [f"營收：{SEGN['ae']}（報告分部）", f"營收：{SEGN['rs']}（報告分部）", f"營收：{SEGN['es']}（報告分部）", "營收：油圧機器（精密機械・ロボット子列）", "營收：ロボット（機器人；精密機械・ロボット子列；命題模組）",
           f"營收：{SEGN['pm']}（報告分部）", f"營收：{SEGN['ps']}（報告分部）", f"營收：{SEGN['ot']}（報告分部）",
           "營收（合併）", "檢查：分部合計 − 合併營收", "檢查：子列合計 − 精密機械・ロボット分部", "營收年增率", "營業成本", "毛利", "毛利率", "銷售及管理費用", "持分法投資損益＋其他收支淨額",
           "營業費用（＝銷管費用 − 持分法投資損益與其他收支淨額）", "營業利益", "營業利益率"] + [f"分部事業利益：{SEGN[k]}" for k, *_ in SEG] + ["分部事業利益調整額（全社費用與消去）",
           "業外：金融損益淨額（其他收入淨額；稅前利益 − 事業利益）", "稅前利益", "所得稅", "稅後淨利（含非支配）", "非支配股東損益", "稅後淨利（歸屬母公司）", "淨利率",
           "股數（百萬股；分割後）", "EPS（基本，日圓；分割後）", "淨利年增率", "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "股利",
           "自由現金流扣股利（收支關卡用）", "參考：全球工業機器人裝機年增（線 2a）", "參考：機器人分野別—半導體向け（含分部間）", "參考：機器人分野別—一般產機與車體組立・塗裝（含分部間）",
           "參考：機器人分野別合計（含分部間）", "參考：機器人占合併營收", "參考：機器人占合併營業利益（假設機器人利益率＝精密機械・ロボット分部利益率）"]
    assert len(KEYS) == len(LAB)
    SEGK = ["seg_ae", "seg_rs", "seg_es", "seg_pm", "seg_ps", "seg_ot"]
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            segsum = "+".join(cell(k) for k in SEGK)
            opsum = "+".join(cell(f"op_{k}") for k, *_ in SEG)
            yy = str(y)[2:]; py = str(y - 1)[2:]
            if y <= 2025:
                for k, hk in (("rev", "rev"), ("cogs", "cogs"), ("gp", "gp"), ("sga", "sga"), ("eqo", "eqo"), ("op", "op"), ("fin", "nonop"), ("pbt", "pbt"), ("tax", "tax"),
                              ("nci", "nci"), ("ni", "ni"), ("eps", "eps"), ("da", "da"), ("cx", "cx"), ("s_robo", "robo"), ("f_semi", "semi"), ("f_nsemi", "nsemi")) \
                        + tuple((f"seg_{k}", f"seg_{k}") for k, *_ in SEG) + tuple((f"op_{k}", f"op_{k}") for k, *_ in SEG):
                    w(k, f"=h_{hk}_{yy}")
                w("s_hydr", f'=IF(ISNUMBER({cell("s_robo")}),{cell("seg_pm")}-{cell("s_robo")},"未找到")')
                w("f_tot", f'=IF(ISNUMBER({cell("f_semi")}),{cell("f_semi")}+{cell("f_nsemi")},"未找到")')
                w("gm", f"={cell('gp')}/{cell('rev')}"); w("opex", f"={cell('sga')}-{cell('eqo')}"); w("opm", f"={cell('op')}/{cell('rev')}")
                w("cont", f"={cell('pbt')}-{cell('tax')}"); w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", f"={cell('ni')}/{cell('eps')}*1000")
                w("chk1", f"=ROUND({segsum}-{cell('rev')},2)")
                w("chk2", f'=IF(ISNUMBER({cell("s_robo")}),ROUND({cell("s_hydr")}+{cell("s_robo")}-{cell("seg_pm")},6),"未找到")')
                w("op_adj", f"={cell('op')}-({opsum})")
                w("robsh", f'=IF(ISNUMBER({cell("s_robo")}),{cell("s_robo")}/{cell("rev")},"未找到")')
                w("robop", f'=IF(ISNUMBER({cell("s_robo")}),{cell("op_pm")}*{cell("s_robo")}/{cell("seg_pm")}/{cell("op")},"未找到")')
                if y == 2023:
                    w("gr", f"={cell('rev')}/h_rev_22-1"); w("nig", f"={cell('ni')}/h_ni_22-1")
                else:
                    w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M\")")
                continue
            if y == 2026:
                for pk, _n, gk, _v, _f, _t in REVL: w(pk, f"={gk}*(1+g_anc)")
                for k, *_ in SEG: w(f"op_{k}", f"=guid_op_{k}*(1+g_anc)")
                w("op_adj", f"=guid_op*(1+g_anc)-({opsum})")
                w("gp", f"=gm_fy26*{cell('rev')}"); w("eqo", "=eqo_fy26"); w("sga", f"={cell('gp')}+{cell('eqo')}-{cell('op')}")
                w("fin", "=guid_pbt-guid_op"); w("nci", "=nci_fc")
                w("tax", f"={cell('pbt')}-(guid_ni*(1+g_anc)+nci_fc)")
                w("da", "=guid_da"); w("cx", "=guid_cx"); w("dwc", "=dwc_fy26"); w("div", f"=divd_fy26*{cell('sh')}/1000")
                w("f_semi", "=guid_semi"); w("f_nsemi", "=guid_nsemi")
            else:
                per = "n" if y == 2027 else "l"
                for pk, _n, _gk, _v, f, two in REVL:
                    if f: w(pk, f"={prev(pk)}*(1+{f}{per if two else ''}_{s})")
                rx = "*robx" if y == 2027 else ""
                w("f_semi", f"={prev('f_semi')}*(1+gsem{per}_{s}){rx}")
                w("f_nsemi", f"={prev('f_nsemi')}*(1+{cell('instg')})*(1+shr_{s})" + (f"*(1+rcyc_{s})" if y == 2027 else "") + rx)
                w("s_robo", f"={prev('s_robo')}*{cell('f_tot')}/{prev('f_tot')}")
                for k, *_ in SEG:
                    base = f"(($F{R['op_' + k]}-oneoff_pm)/$F{R['seg_' + k]})" if k == "pm" else f"(($F{R['op_' + k]}-oneoff_ps)/$F{R['seg_' + k]})" if k == "ps" else f"(($F{R['op_' + k]}+oneoff_ae)/$F{R['seg_' + k]})" if k == "ae" else f"($F{R['op_' + k]}/$F{R['seg_' + k]})"
                    w(f"op_{k}", f"=({base}+(mtgt_{k}_{s}-{base})*{y - 2026}/6+madj)*{cell('seg_' + k)}")
                w("op_adj", f"=-adj_r*{cell('rev')}")
                w("sga", f"=$F{R['sga']}*(1+sga_el*({cell('rev')}/$F{R['rev']}-1))"); w("eqo", "=eqo_fc"); w("gp", f"={cell('op')}+{cell('sga')}-{cell('eqo')}")
                w("fin", "=nonop"); w("tax", f"={cell('pbt')}*tax_w"); w("nci", "=nci_fc")
                w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}"); w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
                w("div", f"=MAX({prev('div')},pay_r*{cell('ni')})")
                w("instg", f"=inst_fy{yy}_{s}/inst_fy{py}_{s}-1")
            w("f_tot", f"={cell('f_semi')}+{cell('f_nsemi')}")
            w("seg_pm", f"={cell('s_hydr')}+{cell('s_robo')}")
            w("rev", f"={segsum}")
            w("chk1", f"=ROUND({segsum}-{cell('rev')},6)"); w("chk2", f"=ROUND({cell('s_hydr')}+{cell('s_robo')}-{cell('seg_pm')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1")
            w("op", f"={opsum}+{cell('op_adj')}"); w("opm", f"={cell('op')}/{cell('rev')}")
            w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}"); w("opex", f"={cell('sga')}-{cell('eqo')}")
            w("pbt", f"={cell('op')}+{cell('fin')}")
            w("cont", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('cont')}-{cell('nci')}")
            w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", "=sh_v"); w("eps", f"={cell('ni')}/{cell('sh')}*1000")
            w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M（前一年為虧損）\")")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("fcfad", f"={cell('fcff')}-{cell('div')}")
            w("robsh", f"={cell('s_robo')}/{cell('rev')}")
            w("robop", f"=({cell('op_pm')}" + ("-oneoff_pm" if y == 2026 else "") + f")*{cell('s_robo')}/{cell('seg_pm')}/{cell('op')}")
        P.cell(R["instg"], 2, "FY2023–FY2026 不用（機器人起點取公司計畫）")
        P.cell(R["seg_ae"], 2, "FY2026＝公司計畫；FY2027 起＝前一年 ×(1＋該分部成長率)")
        P.cell(R["s_robo"], 2, "命題模組：前一年 × 分野別合計年增（半導體向け自設成長；其餘＝線 2a 裝機年增 × 份額與價格 × FY2027 循環偏離）")
        P.cell(R["op_ae"], 2, "FY2026 含應收債權評價損；FY2027 起＝分部營收 ×（FY2026 計畫利益率加回該筆損失後，線性收斂到 FY2032 目標利益率 ＋ 調整）")
        P.cell(R["op_pm"], 2, "FY2026 含和解金；FY2027 起的起點利益率扣除和解金")
        P.cell(R["op_ps"], 2, "FY2026 含美國關稅退還；FY2027 起的起點利益率扣除該筆")
        P.cell(R["op"], 2, "＝事業利益（IFRS 公司口徑；含持分法投資損益）")
        P.cell(R["gp"], 2, "FY2026＝毛利率假設 × 營收；FY2027 起＝事業利益 ＋ 銷管 − 持分法與其他（拆分用）")
        P.cell(R["sga"], 2, "FY2026＝毛利 ＋ 持分法與其他 − 事業利益；FY2027 起＝FY2026 ×(1＋彈性 × 營收相對 FY2026 增幅)")
        P.cell(R["tax"], 2, "FY2026＝稅前 −（計畫淨利＋非支配）（Derived）；FY2027 起＝稅前 × 有效稅率")
        P.cell(R["sh"], 2, "FY2023–25＝淨利 ÷ EPS（分割後）；FY2026 起＝評價日股數（2026-07 增資後）")
        P.cell(R["dwc"], 2, "FY2023–25 未填（不進估值）；FY2026＝對齊公司 FCF 計畫的推導值")
        P.cell(R["fcff"], 2, "NOPAT＝事業利益 ×(1 − 有效稅率)；股票報酬未揭露重大金額（不加回）")
        P.cell(R["div"], 2, "FY2026＝每股 40 × 股數；FY2027 起＝MAX(前一年, 配息率 × 淨利)")
        for k in ("gr", "gm", "opm", "nim", "nig", "instg", "robsh", "robop"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 60; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")
        dn(f"pl_robo_{s}", f"PL!$C${PR[s]['s_robo']}:$L${PR[s]['s_robo']}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-09-30，明確期 FY2027–FY2032（3 月期，期中慣例：FY2027 折現 1.0 年），Stub（2026-10 至 2027-03）＝公司 FCF 計畫 − 上期實績；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（¥B）"; D["B4"] = "=px*sh_v/1000"
    D["A5"] = "負債 D（有息負債＋租賃代理）"; D["B5"] = "=debt_v-cb_dil*cb_debt+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金與投資（2026-09-30）＝現金 − 有息負債 − 租賃代理 − 非支配 − 類債 × 計入比例 ＋ 其他金融資產 × 計入比例"
    D["B10"] = "=cash_v-(debt_v-cb_dil*cb_debt)-lease_v-mi_v-dlike_k*dlike_v+inv_k*inv_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"
    D["B11"] = "=ROUND(((px*sh_v/1000)*(rf+beta*(erp+crp))+(debt_v-cb_dil*cb_debt+lease_v)*kd*(1-tax_w))/((px*sh_v/1000)+debt_v-cb_dil*cb_debt+lease_v)+wacc_adj-wacc,9)"
    for rr_ in range(3, 11): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0.0"
    DR = {}; rr = 13
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（事業利益）", "NOPAT", "＋折舊攤銷", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op']}"; D[f"{c}{b+1}"] = f"={c}{b}*(1-tax_w)"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},9)"
            D[f"{c}{b+7}"] = f"=stub_frac+0.5+{j}"; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底，2033-03-31）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^(stub_frac+6)"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金與投資（2026-09-30）", "=dcf_nc"),
                 ("＋Stub 期自由現金流（2026-10 至 2027-03；公司 FCF 計畫 − 上期實績）", "=stub_fcf"),
                 ("− 尚待買回金額（無公告中的買回額度）", 0),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}+B{t+7}"),
                 ("每股價值（評價日）", f"=MAX(0,B{t+8})/sh_v*1000"),
                 ("DCF 情境價值推到目標時點（×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-dps_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+11}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到目標時點）", f"=MAX(0,(B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^(stub_frac+6))+B{t+5}+B{t+6}+B{t+7})/sh_v*1000*(1+ke)^t_tgt-dps_tgt")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF（預設權重一半）＋ Comparable（分部利益加權同業前瞻 P/E × 情境 NTM EPS，其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）。股價與每股數字為 2026-04-01 一拆五後口徑"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到目標時點", [f"=dcf_{s}" for s in SC], "DCF 頁")
    r_cu = vrow("Comparable（未調整）：分部利益加權同業前瞻 P/E × 情境 NTM EPS", [f"=pe_mix*(ntm_w*PL!G{PR[s]['eps']}+(1-ntm_w)*PL!H{PR[s]['eps']})" for s in SC],
                "NTM＝目標時點起算 12 個月：FY2027（2028年3月期）剩餘月份＋FY2028（2029年3月期）；倍數見 In 頁 H 節")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "相對倍數係數 1.00（未調整：缺歷史相對倍數）")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ 其餘權重 × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（日圓）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權，進加權）", f"=E{r_ca}")
    r_cons = one("市場共識目標價（賣方 14 位平均；資料商 2026-10-09 頁面）", "=cons_tp", "只作對照（Interested-party；第 2 季決算前）")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（¥B；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")   # 補充 7：跨頁範圍只在開頭寫工作表名
    V.cell(vr, 6, "PL 頁 FY2026–FY2030 五格相加（F 到 J 欄）")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gchk = one("檢查：收支關卡情境 B − PL 頁 FY2026–FY2030 五格逐格相加（應為 0）",
                 f"=ROUND(C{r_gate}-(" + "+".join(f"PL!{c}{PR['B']['fcfad']}" for c in "FGHIJ") + "),9)", "補充工作單第 7 點的自我檢查")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0"))&"／"&TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,IF(B{r_up}>=-0.5,-0.5,-9))))),"#,##0")', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    one("期間：模型折現（評價日 2026-09-30 → 目標時點，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    B_ = PR["B"]
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B 目標時點起算 NTM EPS", f"=B{r_tp}/(ntm_w*PL!G{B_['eps']}+(1-ntm_w)*PL!H{B_['eps']})", "分母：模型情境 B NTM EPS")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{B_['eps']}", "分母：模型情境 B FY2027")
    r_pe2 = one("現行前瞻 P/E（現價 ÷ FY2026 公司計畫 EPS）÷ Comparable 採用倍數", "=pe_self/pe_mix", "只作對照；分母口徑不同（公司計畫對模型 EPS）")
    r_pb = one("現價 ÷ 每股淨資產（2026-09-30 歸屬母公司權益 ÷ 股數）", "=px/(bv_v/sh_v*1000)", "只作對照")
    r_tvb = one("DCF 終值占 EV（情境 B）", f"=DCF!B{DR['B']['tvs']}", "超過 80% 時在報告標示")
    r_rob1 = one("實體 AI 分部（機器人）占 FY2026 合併營收（公司計畫）", f"=PL!F{B_['robsh']}", "FY2025 實績見 PL 頁")
    r_rob2 = one("實體 AI 分部（機器人）占估值比重（＝占情境 B FY2027 合併營業利益；推估）", f"=PL!G{B_['robop']}",
                 "公司不揭露機器人事業利益；假設機器人利益率＝精密機械・ロボット分部利益率（Assumed）。DCF 與 Comparable 都以全公司單一折現率與單一倍數計，故占估值≈占利益")
    opsumB = "(" + "+".join(f"PL!G{B_['op_' + k]}" for k, *_ in SEG) + ")"
    r_sh = {}
    for k, *_ in SEG:
        if k in ("rs", "ot"): continue
        r_sh[k] = one(f"{SEGN[k]}占情境 B FY2027 六分部事業利益", f"=PL!G{B_['op_' + k]}/{opsumB}", "分母為調整額之前的六分部合計")
    r_g1 = one("同業子群中位數（純展示）：機器人與自動化（Fanuc、Nabtesco、Daifuku、Nidec、SMC）", "=MEDIAN(pe_fanuc,pe_nab,pe_daifuku,pe_nidec,pe_smc)", "不進目標價")
    r_g2 = one("同業子群中位數（純展示）：軸承、線性與綜合機械（NSK、THK、不二越）", "=MEDIAN(pe_nsk,pe_thk,pe_nachi)", "不進目標價")
    for rr_ in [r_up, r_a1, r_a2, r_a3, r_rob1, r_rob2, r_tvb] + list(r_sh.values()): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for rr_ in (r_tp, r_dcft, r_cmpt): V[f"B{rr_}"].number_format = "#,##0"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, pe1=r_pe1, pe2=r_pe2, gj=r_gj, cons=r_cons, wk=r_wk,
              rob1=r_rob1, rob2=r_rob2, g1=r_g1, g2=r_g2, pb=r_pb, tvb=r_tvb, gchk=r_gchk, **{"sh_" + k: v for k, v in r_sh.items()})

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司計畫、市場共識對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或共識", "差", "說明"])
    rc = [("FY2026 營收", f"=PL!F{B_['rev']}", "=guid_rev", "公司計畫（Interested-party）；分部合計")] + \
         [(f"FY2026 {SEGN[k]}營收", f"=PL!F{B_['seg_' + k]}", v, "公司計畫") for k, _n, _z, v, _o in SEG] + \
         [("FY2026 營業利益（事業利益）", f"=PL!F{B_['op']}", "=guid_op", "公司計畫"),
          ("FY2026 稅前利益", f"=PL!F{B_['pbt']}", "=guid_pbt", "公司計畫"),
          ("FY2026 歸屬母公司淨利", f"=PL!F{B_['ni']}", "=guid_ni", "公司計畫"),
          ("FY2026 EPS（模型 B）vs 公司計畫 EPS", f"=PL!F{B_['eps']}", "=guid_eps", "股數口徑：模型用 2026-09-30 股數（增資後 873.5 百萬股），公司短信 133.69 的平均股數口徑未能還原（懷疑抽取或口徑差，見 README）"),
          ("FY2027 營業利益率（模型 B）vs 公司目標", f"=PL!G{B_['opm']}", 0.08, "公司目標 FY2027 事業利益率 8%（2025年度決算説明資料；Interested-party）；模型 B 低於目標"),
          ("FY2030 營業利益率（模型 B）vs 公司目標", f"=PL!J{B_['opm']}", 0.10, "公司目標 2030 年 10% 以上（同上）；模型 B 低於目標"),
          ("FY2030 營收（模型 B）vs 公司 2030 年度目標", f"=PL!J{B_['rev']}", 3300.0, "公司目標 3.3 兆日圓以上（2026-10-06 更新；Interested-party）；模型 B 低於目標"),
          ("FY2030 營業利益（模型 B）vs 公司 2030 年度目標", f"=PL!J{B_['op']}", 330.0, "公司目標 3,300 億日圓以上（同上）；模型 B 低於目標約三成"),
          ("FY2027 EPS（模型 B）vs 賣方共識", f"=PL!G{B_['eps']}", "未找到", "賣方逐年共識 EPS 未找到（資料商頁面僅有前瞻 P/E 15.44，2026-10-09，價 2,278，隱含 NTM EPS 約 148 日圓，未查核，不作依據）"),
          ("加權目標價 vs 賣方平均目標價", "=tp", "=cons_tp", "賣方 14 位平均（資料商 2026-10-09，第 2 季決算前；只作歷史對照）")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}" if b_ != "未找到" else "未找到"); RC.cell(i, 5, n)
        if "營業利益率" in l:
            for L in "BCD": RC[f"{L}{i}"].number_format = "0.0%"
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，build_khi.py 批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 60; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（build_khi.py 以 LibreOffice 批次重算每一案例）；結果為常數快照"
    base_tp = sens["base"]["tp"] if sens else None
    SE["A2"] = "快照基準值（加權，日圓）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，日圓）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.5,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等", "收支關卡（情境 B，¥B）"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, cs["dcf"] / sens["base"]["dcf"] - 1); SE.cell(sr, 8, cs["rt"]); SE.cell(sr, 9, cs.get("gate"))
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0"; SE[f"F{sr}"].number_format = "#,##0"; SE[f"I{sr}"].number_format = "#,##0.0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：相對倍數係數基準即為 1.00（未調整）。毛利率、銷管彈性、持分法與其他收支、配息率的案例對目標價為零：事業利益由分部利益加總決定，毛利與銷管只是拆分；配息率與 FY2026 營運資金只進收支關卡（見最右欄）。線 2a 裝機的情境 B 列不另設區間（線模型低／高已作情境 C／A）。")
    SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線模型成品「下游取數」頁；與線模型不一致的自設值標明理由，不靜默改口徑）；末段為多角化說明（實體 AI 分部比重）"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    def lv(y, code): return LV[f"IR.inst.global.{y}.{code}"]
    rec = []
    for y in (2026, 2027, 2029, 2032):
        a, b_, c_ = lv(y, "lo"), lv(y, "base"), lv(y, "hi")
        rec.append((f"全球工業機器人裝機（含協作）{y}（低／基準／高）", "2a", f"{a[0]/1e4:,.1f} 萬／{b_[0]/1e4:,.1f} 萬／{c_[0]/1e4:,.1f} 萬", "台", "IFR 新裝機口徑、日曆年",
                    f"{L2A} 下游取數!E{a[1]}、E{b_[1]}、E{c_[1]}（ID IR.inst.global.{y}.lo／base／hi）", "Derived",
                    f"In inst_fy{str(y)[2:]}_C／_B／_A → PL 機器人非半導體分野（年增率）", "一致（照取；2028、2030、2031 同法，見 In 頁）；本模型以日曆年對 3 月期會計年度"))
    cn = LV["IR.share.china_domestic.2025"]; jo = LV["IR.cycle.jara.orders_fc.2026"]; cy = LV["IR.cycle.cn_prod.ytd_yoy"]
    rec += [("中國裝機國產品牌占比 2025", "2a", f"{cn[0]:.0%}", "%", "IFR", f"{L2A} 下游取數!E{cn[1]}（ID IR.share.china_domestic.2025）", "Verified", "shr_C 說明（未進公式）", "一致（只作情境 C 份額流失的依據）"),
            ("中國工業機器人產量 2026 年 1–9 月年增", "2a", f"{cy[0]:+.1%}", "%", "國家統計局產量口徑", f"{L2A} 下游取數!E{cy[1]}（ID IR.cycle.cn_prod.ytd_yoy）", "Verified", "未進公式（對照 FY2026 公司計畫機器人營收 +29%）", "一致"),
            ("JARA 2026 全年受注預測", "2a", f"{jo[0]/1e3:,.0f}", "十億日圓", "含非會員", f"{L2A} 下游取數!E{jo[1]}（ID IR.cycle.jara.orders_fc.2026）", "Interested-party", "rcyc_A 說明（未進公式）", "一致"),
            ("機器人—半導體向け營收年增（gsemn、gseml 的 A／B／C）", "2a", "FY2027 +30%／+15%／−10%；之後 +12%／+7%／+2%", "%/年", "自設", "線 2a 口徑不含半導體設備用機器人的獨立變數", "Assumed", "PL 機器人分野別（半導體向け）", "自設（線模型無對應）：半導體向け占 FY2026 計畫機器人分野別營收 42%，隨晶圓廠設備投資循環，不隨 IFR 裝機；晶圓廠設備投資屬其他專案，本模型未讀"),
            ("機器人—非半導體分野份額＋價格年變化（shr_A／B／C）", "2a", "+2%／0%／−3%", "%/年", "自設", "線 2a 無個別廠商份額變數", "Assumed", "PL 機器人分野別（非半導體）", "自設（線模型無對應）"),
            ("FY2027 機器人非半導體分野循環偏離（rcyc_A／B／C）", "2a", "+5%／0%／−10%", "%", "自設", "線 2a 低情境 2027 裝機年增仍為正", "Assumed", "PL 機器人分野別（非半導體）FY2027", "不一致（自設）：線模型低情境沒有負成長年；單一公司需有循環下行情境"),
            ("每台機器人售價、川崎重工出貨台數", "2a", "未找到", "台、日圓", "—", "公司不揭露台數；線 2a 輸入頁的本體均價未用", "—", "未進公式", "未使用：機器人營收以金額年增推導，不拆台數 × 單價（缺公司台數）"),
            ("人形機器人相關變數", "2b", "未使用", "—", "—", "—", "—", "無", "未使用：公司未揭露人形機器人（Kaleido）營收或出貨（未找到）；2026-11 說明會僅提到社交機器人試作機")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    m = 3 + len(rec) + 1
    RE.cell(m, 1, "多角化說明（補充工作單第 5 點）").font = BOLD; m += 1
    RE.cell(m, 1, "實體 AI 分部（機器人）占 FY2025 實績營收"); RE.cell(m, 3, f"=PL!E{B_['robsh']}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "PL 頁"); RE.cell(m, 9, "公司決算説明資料：機器人 929 億 ÷ 合併 23,112 億日圓"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 分部（機器人）占 FY2026 公司計畫營收"); RE.cell(m, 3, f"=Val!B{r_rob1}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "公司計畫：機器人 1,200 億 ÷ 合併 25,600 億日圓"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 分部（機器人）占估值比重（推估）"); RE.cell(m, 3, f"=Val!B{r_rob2}"); RE.cell(m, 7, "Assumed"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "公司不揭露機器人事業利益；假設機器人利益率＝精密機械・ロボット分部利益率，占情境 B FY2027 合併營業利益的比例；區間：機器人利益率為分部的 0.5–1.5 倍時約為本值的 0.5–1.5 倍"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "評等主要由哪個分部決定")
    RE.cell(m, 3, '="' + "、".join(f'{SEGZ[k]} "&TEXT(Val!B{r_sh[k]},"0%")&"' for k in ("ae", "es", "ps", "pm")) + '（占情境 B FY2027 六分部事業利益；其中機器人約 "&TEXT(Val!B' + str(r_rob2) + ',"0%")&"）"')
    RE.cell(m, 9, "評等由航太系統、能源與船舶兩個分部的利益率與成長、全公司折現率與同業倍數決定；機器人營收水準單一驅動的反解見 Recon 頁")
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("PW1100G-JM 引擎追加損失（FY2023 已認列；返金負債 834 億日圓）", "部分（dlike_k 0–1）", "返金負債計入類債七成；公司表示將來損失估計無變更；追加損失金額缺證據", "公司決算説明資料的返金負債餘額、RTX 公告"),
             ("防衛省占營收一成以上（FY2026 計畫防衛關連 5,140 億日圓，約兩成）", "否", "單一客戶但為政府預算，流失情境缺證據；交貨延遲已造成 FY2026 期ずれ", "防衛預算、航空宇宙システム季營收"),
             ("美國關稅與二輪品質問題（パワースポーツ＆エンジン）", "是（mtgt_ps_C、gpsn_C）", "情境 C：分部利益率 4%、FY2027 營收 −4%", "先進國二輪批售台數、關稅稅率"),
             ("匯率（美元每 1 日圓影響事業利益約 30 億日圓）", "否", "公司計畫匯率美元 150 日圓，上期實績 158；未逐年建模，金融損益的匯兌基準為 0", "USDJPY"),
             ("自由現金流偏弱、需外部融資（2026-07 增資 934 億＋轉換社債 1,010 億日圓）", "是（fc_cx、fc_wc、stub_fcf、收支關卡）", "收支關卡各情境數值見 Val 頁；Sens 列出各案例的收支關卡", "半期自由現金流、有息負債、Net D/E"),
             ("轉換社債稀釋（潛在股數約 2,600 萬股，2.97%）", "是（cb_dil 高案）", "轉換價額 3,913／3,783 日圓，價外", "股價相對轉換價額"),
             ("半導體設備投資循環（機器人半導體向け占四成）", "是（gsemn_C、gseml_C）", "情境 C：FY2027 −10%", "公司機器人分野別季營收、晶圓廠設備商訂單"),
             ("中國國產機器人價格競爭、汽車產線投資回落", "是（shr_C、rcyc_C）", "情境 C", "車體組立・塗裝分野營收、JARA 對中國出口"),
             ("折現率與終值（終值占 EV 高）", "是（wacc_adj、beta、erp、tv_alt）", "Sens 列 WACC +2pt 案與終值替代法", "有息負債水準、公司債利率"),
             ("租賃負債、其他金融資產內容未找到", "部分（lease_v 0–217；其他金融資產不計，inv_k 0–1）", "區間寬", "有價證券報告書附註"),
             ("人形機器人（Kaleido）、社交機器人或實體 AI 新業務", "否", "公司未揭露相關營收（未找到）；不建子列", "公司新產品發表、轉換社債資金用途（實體 AI 研發約 305 億日圓的一部分）")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([TS25, TS24, PR25, TS2Q, PR2Q, QA2Q, CBPR, KAB, SAS, SAI, SAP, "7011、7013 於 2026-12-17 收盤（單一來源）："+"https://noirinvestor.substack.com/p/japan-set-a-record-66-trillion-defense", YCL, JGB10,
                            L2A + "（下游取數、追蹤指標）", "physical_ai/map/profiles/7012.md（公司檔案；背景，數字未作依據）",
                            "同業 EPS：physical_ai/fanuc、nabtesco、nachi、daifuku、nsk、thk、nidec、smc 各 README.md（情境 B EPS）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"川崎重工業 Kawasaki Heavy Industries（7012.T）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-25（2026年度第 2 四半期決算 2026-11-10：決算短信、決算説明資料、說明會逐字稿）；成品日 2026-12-25；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 日圓，2026-04-01 一拆五後口徑）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：川崎重工是航太（防衛與民航機、航空引擎）、能源與船舶、動力運動、鐵道車輛、油壓與機器人的綜合重工，機器人（半導體晶圓搬運、汽車產線、一般產業）只占營收約百分之五；股價由航太與能源兩個分部的利益率、動力運動的回升與自由現金流能否轉正決定，機器人是成長最快的子列，但不是主要的價值來源"
    RD["A4"] = (f'="在各分部利益率由 FY2026 公司計畫線性收斂到 FY2032 假設值（情境 B 合併營業利益率 FY2032 "&TEXT(PL!L{B_["opm"]},"0.0%")&"）、分部利益加權同業前瞻 P/E "&TEXT(pe_mix,"0.0")&" 倍（重工同業 "&TEXT(pe_hvy,"0.0")&"、機械與機器人同業 "&TEXT(pe_med,"0.0")&"）、WACC "&TEXT(wacc,"0.0%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 日圓（DCF "&TEXT(Val!B{r_dcft},"#,##0")&"、Comparable "&TEXT(Val!B{r_cmpt},"#,##0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0.0")&" 十億日圓）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 日圓。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = "失效條件（可觀察）：2027-05 公布的 FY2026 實績事業利益低於公司計畫 1,850 億日圓，或 FY2027 公司計畫事業利益率低於 FY2026；FY2026 全年自由現金流未達計畫 200 億日圓；航空宇宙システム事業利益率回落到 8% 以下；機器人半導體向け季營收年增轉負；Net D/E 回升超過 0.7 倍"
    RD["A7"] = (f'="多角化：實體 AI 分部（機器人）占 FY2026 公司計畫營收 "&TEXT(Val!B{r_rob1},"0.0%")&"、占估值約 "&TEXT(Val!B{r_rob2},"0.0%")&"（假設機器人利益率等於精密機械・ロボット分部利益率的推估）；占情境 B FY2027 六分部事業利益：航太系統 "&TEXT(Val!B{r_sh["ae"]},"0%")&"、能源與船舶 "&TEXT(Val!B{r_sh["es"]},"0%")&"、動力運動與引擎 "&TEXT(Val!B{r_sh["ps"]},"0%")&"、精密機械與機器人 "&TEXT(Val!B{r_sh["pm"]},"0%")&"。評等主要由航太系統與能源與船舶兩個分部的利益率、折現率與同業倍數決定，不是由機器人決定。範圍：全公司六個報告分部、精密機械・ロボット兩條子列；Comparable 取用目標時點起算 12 個月 EPS；不讀算力線模型。HTML 展示層見 dist/ 同名 .html"')
    RD["A8"] = (f'="命題回覆：問：全公司利益率與現金流能否支持高於現價的目標價？答：情境 B FY2027 EPS "&TEXT(PL!G{B_["eps"]},"#,##0")&" 日圓，現價為其 "&TEXT(px/PL!G{B_["eps"]},"0.0")&" 倍，Comparable 採用倍數 "&TEXT(pe_mix,"0.0")&" 倍；加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 日圓，其中 DCF 腿在 WACC "&TEXT(wacc,"0.0%")&" 下終值占企業價值 "&TEXT(Val!B{r_tvb},"0%")&"；情境 B FY2026–30 自由現金流扣股利合計 "&TEXT(Val!C{r_gate},"#,##0.0")&" 十億日圓。問：機器人有多重要？答：機器人占情境 B FY2027 合併營收 "&TEXT(PL!G{B_["robsh"]},"0.0%")&"、占估值約 "&TEXT(Val!B{r_rob2},"0.0%")&"（推估），結論不靠機器人（模型輸出，非獨立證據）。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_khi")
    os.makedirs(d, exist_ok=True)
    return "file://" + d

def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 16):
        chunk = srcs[i:i + 16]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_khi"]); continue
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value,
             gate=V[f"C{VR['gate']}"].value)
    if DR:
        I = wb["In"]; w = {}; wd = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "w_dcf": wd = row[4]
            if row[0] == "pe_mix": d["pe_mix"] = row[4]
        alt = sum(w[s] * wb["DCF"][f"B{DR[s]['alt']}"].value for s in SC)
        d["alt_dcf"] = alt; d["alt_tp"] = wd * alt + (1 - wd) * d["cmp"]
    return d

def run_cases(ovs):
    """ovs：[(tag, ov)] → {tag: vals}；LibreOffice 批次重算。"""
    d = tempfile.mkdtemp(prefix="khi_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
    for tag, ov in ovs:
        p = os.path.join(d, f"c_{tag}.xlsx"); VR, _, DR = build(p, ov); paths.append(p)
    outs = recalc_many(paths, os.path.join(d, "o"))
    res = {tag: read_vals(o, VR, DR if tag == "base" else None) for (tag, _), o in zip(ovs, outs)}
    shutil.rmtree(d, ignore_errors=True); return res

def in_val(k, col):
    for row in ROWS:
        if row[0] == k:
            return row[{"lo": 3, "base": 4, "hi": 5}[col]]
    raise KeyError(k)

def fingerprint():
    return hashlib.sha1(json.dumps([r for r in ROWS], ensure_ascii=False, default=str).encode()).hexdigest()[:10]

def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

DRV = {"gm_fy26": "FY2026 毛利率", "eqo_fy26": "FY2026 持分法與其他收支", "nci_fc": "非支配股東損益", "dwc_fy26": "FY2026 營運資金增加", "g_anc": "FY2026 實績相對公司計畫",
       "oneoff_pm": "FY2026 一次性和解金", "oneoff_ps": "FY2026 一次性關稅退還", "oneoff_ae": "FY2026 航太一次性評價損加回", "gsemn_B": "機器人半導體向け年增 FY2027（情境 B）", "gseml_B": "機器人半導體向け年增 FY2028–32（情境 B）",
       "shr_B": "機器人非半導體份額＋價格年變化（情境 B）", "rcyc_B": "FY2027 機器人非半導體循環偏離（情境 B）", "robx": "機器人營收水準乘數",
       "gaen_B": "航太營收年增 FY2027（情境 B）", "gael_B": "航太營收年增 FY2028–32（情境 B）", "gesn_B": "能源與船舶營收年增 FY2027（情境 B）", "gesl_B": "能源與船舶營收年增 FY2028–32（情境 B）",
       "ghyn_B": "油壓機器營收年增 FY2027（情境 B）", "ghyl_B": "油壓機器營收年增 FY2028–32（情境 B）", "gpsn_B": "動力運動營收年增 FY2027（情境 B）", "gpsl_B": "動力運動營收年增 FY2028–32（情境 B）",
       "grs_B": "鐵道車輛營收年增（情境 B）", "got_B": "其他分部營收年增（情境 B）",
       "mtgt_ae_B": "航太 FY2032 事業利益率（情境 B）", "mtgt_rs_B": "鐵道車輛 FY2032 事業利益率（情境 B）", "mtgt_es_B": "能源與船舶 FY2032 事業利益率（情境 B）",
       "mtgt_pm_B": "精密機械與機器人 FY2032 事業利益率（情境 B）", "mtgt_ps_B": "動力運動 FY2032 事業利益率（情境 B）", "mtgt_ot_B": "其他分部 FY2032 事業利益率（情境 B）",
       "adj_r": "全社費用與消去 ÷ 營收", "madj": "各分部事業利益率額外調整", "sga_el": "銷管費用彈性", "eqo_fc": "持分法與其他收支（FY2027 起）", "nonop": "金融損益淨額", "tax_w": "有效稅率",
       "fc_da": "折舊 ÷ 營收", "fc_cx": "資本支出 ÷ 營收", "fc_wc": "營運資金 ÷ 營收增量", "pay_r": "配息率", "cb_dil": "轉換社債稀釋（全數轉換）", "lease_v": "租賃負債代理", "dlike_k": "類債計入比例",
       "inv_k": "其他金融資產計入比例", "stub_fcf": "下期自由現金流（Stub）", "beta": "β", "erp": "股權風險溢酬", "g_cap": "永續成長率上限", "ronic_sp": "RONIC − WACC", "wacc_adj": "WACC 調整",
       "w_dcf": "DCF 權重", "pe_med": "機械與機器人同業前瞻 P/E 中位數", "pe_hvy": "重工同業前瞻 P/E", "w_hvy": "重工同業倍數的套用比重"}
BETA_B = statistics.median([0.67 * 0.95 + 0.33, 0.67 * 0.92 + 0.33, 0.67 * 0.38 + 0.33])
FXD = {"pe_med": PE_MED, "pe_hvy": None}
CASES = [(r[0], DRV[r[0]]) for r in ROWS if r[0] != "sec" and (r[3] is not None or r[5] is not None)]


def solve_batch(key, lo, hi, targets, px0):
    """格點批次重算（13 點）→ 對每個目標上檔找相鄰兩點線性內插；再以 5 點細格點精修一次。"""
    import numpy as np
    xs = list(np.linspace(lo, hi, 13))
    res = run_cases([(f"g{i}", {key: float(x)}) for i, x in enumerate(xs)])
    ys = [res[f"g{i}"]["up"] for i in range(len(xs))]
    out = {}
    for tgt in targets:
        if tgt is None: continue
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0), None)
        if br is None: out[tgt] = None; continue
        a, b_ = xs[br], xs[br + 1]
        xs2 = list(np.linspace(a, b_, 5)); r2 = run_cases([(f"f{i}", {key: float(x)}) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(5)]
        j = next(i for i in range(4) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0)
    return out


def scan_names(path):
    """補充工作單第 3 點：具名儲存格不得長得像儲存格位址，也不得以 R／C 接數字開頭。"""
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names)
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return names, bad


def gate_check(path, VR, PR):
    """補充工作單第 7 點：收支關卡公式結尾不是工作表名接數字，且數值等於 PL 頁 FY2026–FY2030 五格相加。"""
    wf = openpyxl.load_workbook(path); wv = openpyxl.load_workbook(path, data_only=True)
    out = []
    for j, s in enumerate(SC):
        c = "BCD"[j] + str(VR["gate"])
        f = wf["Val"][c].value; v = wv["Val"][c].value
        five = sum(wv["PL"][f"{L}{PR[s]['fcfad']}"].value for L in "FGHIJ")
        ok = (not re.search(r":[A-Za-z]+![A-Z]+\d+\)?$", f)) and (not re.search(r":PL\d+", f)) and re.search(r":\$?J\$?\d+\)$", f) is not None and abs(v - five) < 1e-6
        out.append((s, f, v, five, ok))
    return out


def main():
    px0 = in_val("px", "base")
    jobs = [("base", {})]; meta = []
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if k == "beta": v = BETA_B + (-0.3 if side == "lo" else 0.3)
            if v is None: continue
            b_ = in_val(k, "base")
            if not isinstance(b_, (int, float)): b_ = FXD.get(k, BETA_B if k == "beta" else None)
            if b_ is not None and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v})); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    for tag, drv, st, key, ov in (
            ("avg_oct", "重工同業改用 IHI 與三菱重工平均、用十月報價（與兩家 12 月 17 日後和川崎重工同漲約一成時的平均相近）", "pe_hvy＝23.2", "pe_hvy", {"pe_hvy": 23.2}),
            ("only_mhi", "重工同業只用三菱重工（最新收盤）", "pe_hvy＝pe_mhi", "pe_hvy", {"pe_hvy": "=pe_mhi"}),
            ("ihi_up", "IHI 倍數上調一成（12 月 17 日後與川崎重工同漲）", "pe_hvy＝18.7", "pe_hvy", {"pe_hvy": 18.7}),
            ("ihi_cut", "IHI 倍數打九折（品質事件）", "pe_hvy＝15.3", "pe_hvy", {"pe_hvy": 15.3}),
            ("old_cmp", "v0.1 做法：只用機械與機器人同業", "w_hvy＝0", "w_hvy", {"w_hvy": 0.0}),
            ("gv2030", "公司 2030 年度利益率目標 10% 達成（營收仍用模型）", "madj＝0.024", "madj", {"madj": 0.024}),
            ("dcf_only", "只看 DCF", "w_dcf＝1", "w_dcf", {"w_dcf": 1.0}), ("cmp_only", "只看 Comparable", "w_dcf＝0", "w_dcf", {"w_dcf": 0.0})):
        jobs.append((tag, ov)); meta.append((tag, drv, st, key))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    px0 = base["tp"] / (1 + base["up"])   # 換價後的現價（v0.1 終值替代法的上檔誤用建置錨點 1,529）
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    up_ = base["alt_tp"] * (1 + base["up"]) / base["tp"] - 1   # 分母用換價後的現價（px0 是錨點價；2026-12-31 改）
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_), gate=base["gate"]))
    for c in cases: print(c["key"], c["drv"], round(c["tp"]), c["rt"], round(c["gate"], 1))
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("madj", 0.0, -0.06, 0.06, "FY2027 起各分部事業利益率額外調整（三情境同動，其他不變，整本重算）"),
                                    ("robx", 1.0, 0.05, 6.0, "機器人營收水準乘數（FY2027 起，三情境同動）"),
                                    ("wacc_adj", 0.0, -0.02, 0.08, "WACC 調整（三情境同動；只影響 DCF 腿）"),
                                    ("pe_mix", base["pe_mix"], 0.0, 40.0, "Comparable 採用倍數（分部利益加權同業前瞻 P/E；DCF 不受影響）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower], px0)
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.2f}～{hi_:+.2f} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint())
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="khif_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
    bid = f"{VER}-{fingerprint()}"
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    shutil.copy(out, os.path.join(dist, NAME)); shutil.rmtree(tmp, ignore_errors=True)
    OUT = os.path.join(dist, NAME)
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("Sens 狀態", wbv["Sens"]["D4"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    names, bad = scan_names(OUT)
    print(f"具名儲存格掃描：{len(names)} 個名稱，不合規 {len(bad)} 個", bad); assert not bad, bad
    gc = gate_check(OUT, VR, PR)
    for s, f, v, five, ok in gc: print("收支關卡檢查", s, f, round(v, 3), round(five, 3), "通過" if ok else "不符")
    assert all(g[4] for g in gc), gc
    write_readme(OUT, VR, PR, DR, bid, sens, revs, len(names), gc)
    json.dump(dict(company="khi", ticker="7012.T", model_sheet="Q",
                   official_segments=[dict(name=n, label=f"{n} 營收", period="FY2025（2026年3月期）實績", value=v, unit="¥B", source=TS25)
                                      for (k, n, _z, _r, _o), v in zip(SEG, (613.691, 236.203, 433.574, 259.146, 682.812, 85.839))],
                   sublines=[dict(parent="精密機械・ロボット", labels=["子列：油圧機器", "子列：ロボット（機器人）"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：精密機械・ロボット子列合計 − 分部（應為 0）"],
                   note="官方報告分部六個（航空宇宙システム、車両、エネルギーソリューション＆マリン、精密機械・ロボット、パワースポーツ＆エンジン、その他）；精密機械・ロボット之下的油圧機器與ロボット為公司決算説明資料固定揭露的子列，機器人（命題模組）是其中一條。Q 頁列 FY2025 實績、上期與 FY2026 公司計畫；PL 頁三情境另有兩條核對列。FY2023 機器人子列未找到。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    return OUT


def write_readme(path, VR, PR, DR, bid, sens, revs, n_names, gc):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]
    g = lambda c: V[c].value
    f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:8]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.4f')} | {r['base']:.4g} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.1f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f0(g(chr(66+i)+str(VR['dcfr'])))} | {f0(g(chr(66+i)+str(VR['cu'])))} | {f0(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.1f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    rt0 = g(f"B{VR['rt']}")
    flips = [c for c in sens['cases'] if c['rt'] != rt0]
    robust = ("**區間穩健性：不穩健。** 單一輸入取敏感度低／高值或只看單一情境時，下列 " + str(len(flips)) + " 案的估值評等不同於基準（" + rt0 + "）：" +
              "；".join(f"{c['drv']}（{c['set']}）→ {c['rt']}（{f0(c['tp'])}）" for c in flips) + "。評等只在點值成立的部分應視為判斷題。") if flips else \
             ("**區間穩健性：** 全部 " + str(len(sens['cases'])) + " 個單一輸入案例的估值評等都與基準（" + rt0 + "）相同。")
    gneg = [c for c in sens['cases'] if c.get('gate') is not None and c['gate'] < 0]
    gate_txt = ("收支關卡（情境 B）在下列 " + str(len(gneg)) + " 個單一輸入案例轉為負值：" + "；".join(f"{c['drv']}（{c['gate']:,.1f}）" for c in gneg) + "。") if gneg else "全部單一輸入案例的收支關卡（情境 B）都為正。"
    YS = range(2023, 2033)
    D = wb["DCF"]
    B_ = PR["B"]
    peers = "、".join(f"{lab.split('（')[0]} {inv(_k):.1f}" for _k, lab, p, e, _s in PEERS)
    gct = "；".join(f"情境 {s} `{f}`＝{v:,.1f}（PL 五格相加 {five:,.1f}）" for s, f, v, five, ok in gc)
    txt = f"""# physical_ai/khi — 川崎重工業 Kawasaki Heavy Industries（7012.T）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

東證 Prime 上市（亞太掛牌）；3 月決算（IFRS）。FY2026＝2027年3月期（2026-04-01～2027-03-31，公司計畫年度）、FY2025＝2026年3月期（實績）。所屬線：線 2a 工業機器人（`physical_ai/lines/industrial_robot/`）。本 README 的數字由 `build_khi.py` 從重算後的成品讀出產生，不手寫。本模型適用 `docs/plan/高不確定性預估工作原則.md`。

## 股票分割與每股口徑（先讀）
2026-04-01 生效 1 股拆 5 股（基準日 2026-03-31；發行股數 167,921,800 → 839,609,000 股）；2026-07-22 海外募集增發 37,350,000 股，2026-09-30 已發行 876,959,000 股。`physical_ai/data/closes2_20261109_20261120.csv.splits.txt` 沒有 7012.T 的記錄（收盤視窗內無分割），此後的收盤價（含本版現價 {inv('px'):,.0f} 日圓）都已是分割後價格。本模型股數（評價日 {inv('sh_v'):.3f} 百萬股）、EPS、每股股利、目標價全部用分割後口徑；FY2023 EPS 由分割前 151.51 日圓除以 5，FY2024–25 取決算短信的分割後表示值，FY2025 股利 171 日圓（分割前）換算為 34.2 日圓。

## 多角化（先讀）
{RD['A7'].value}

- 機器人占營收：FY2025 實績 {P[f"E{B_['robsh']}"].value*100:.1f}%（929 億 ÷ 23,112 億日圓）、FY2026 公司計畫 {g(f"B{VR['rob1']}")*100:.1f}%（1,200 億 ÷ 25,600 億日圓）。
- 機器人占估值：約 {g(f"B{VR['rob2']}")*100:.1f}%（Assumed：公司不揭露機器人事業利益，假設機器人利益率等於精密機械・ロボット分部利益率；機器人利益率為分部的 0.5–1.5 倍時，比重約為此值的 0.5–1.5 倍）。
- 評等主要由航太系統（占情境 B FY2027 六分部事業利益 {g(f"B{VR['sh_ae']}")*100:.0f}%）與能源與船舶（{g(f"B{VR['sh_es']}")*100:.0f}%）決定，其次為動力運動與引擎（{g(f"B{VR['sh_ps']}")*100:.0f}%）；精密機械與機器人合計 {g(f"B{VR['sh_pm']}")*100:.0f}%。機器人營收水準單一驅動的反解見下方「反解」。

## 未找到與限制（先讀）
- **重工同業倍數證據面窄**：主業的可比同業只有三菱重工與 IHI 兩家（{inv('pe_mhi'):.1f} 倍、{inv('pe_ihi'):.1f} 倍；最新收盤 ÷ 十月資料商頁面隱含的前瞻 EPS），差距大。基準取 IHI（十月近乎同期的報價中川崎重工 15.4 倍，接近 IHI 17.0、遠低於三菱重工 29.4），套在航太、能源與船舶、車輛約 74% 的利益比重；其餘用 8 家機械與機器人同業中位數 {inv('pe_med'):.2f} 倍（{peers}），合併 {inv('pe_mix'):.2f} 倍。改用兩家平均、或退回只用機械與機器人同業的結果都列在 Sens。相對倍數係數 1.00（未調整）。
- **自由現金流是承重項**：公司 FY2026 上期自由現金流 −1,375 億日圓，全年計畫 +200 億日圓（下期需 +1,575 億日圓，`stub_fcf`）；2026-07 以增資 934 億與轉換社債 1,010 億日圓籌資。模型資本支出 6.2%、營運資金 45% × 營收增量為 Assumed／Derived。{gate_txt}
- **未找到**：機器人事業利益、出貨台數與地區別；FY2023 機器人營收；和解金金額（以分部計畫上修 100 億日圓推估）；租賃負債餘額（代理 70，區間 0–217）；其他金融資產內容；2026-09-30 的返金負債與退職給付負債；公司 FY2027–30 現金配置數字（説明資料圖表未能判讀）；FY2026 毛利計畫；賣方逐年共識 EPS（未找到）。
- **公司計畫 EPS 口徑**：決算短信抽取值 133.69 日圓，株探列 135.1 日圓（淨利 1,180 億 ÷ 期末股數）；本模型 FY2026 EPS 以評價日股數計為 {P[f"F{B_['eps']}"].value:,.1f} 日圓。133.69 所隱含的平均股數（約 882.6 百萬股）高於期末流通股數，未能還原，只作對照。
- DCF：WACC {D['B7'].value*100:.2f}%、永續成長率 {D['B8'].value*100:.2f}%；情境 B 終值占企業價值 {g(f"B{VR['tvb']}")*100:.0f}%。事業利益含持分法投資利益（FY2025 241 億日圓），NOPAT 以同一稅率計，略為保守；持分法投資帳面 1,413 億日圓不另加。
- **Comparable 取用期間：目標時點起算 12 個月（NTM）**＝FY2027 剩餘月份與 FY2028 加權（`ntm_w`）；v0.1 用 FY2027，少算約 0.7 年成長。機械與機器人同業分母為各同業在本專案個股模型 README 的情境 B 次年度 EPS（不是賣方共識）；不二越用 2026-11-27 一拆五後口徑。
- **修正紀錄（v0.2，2026-12-25）**：(1) 不二越分割後的分子分母口徑對齊；(2) 主業同業改以重工同業為主、按分部利益加權；(3) 前瞻倍數改乘目標時點起算 12 個月 EPS；(4) DCF 扣除的期間股利加計 FY2027 中間股利；(5) 終值替代法案例的上檔改用換價後現價；(6) 動力運動的利益率起點扣除一次性美國關稅退還 93 億日圓，航太的起點同樣加回一次性應收債權評價損 20 億日圓；(7) 補入公司 10 月 6 日更新的 2030 年度目標作對照（模型未採用達標假設）；(8) 內容不明的其他金融資產 790 億日圓改為不計（原計一半）；(9) 三菱重工倍數由十月的 29.4 倍換算到 12 月 17 日收盤；(10) 同業中 Nabtesco、大福、SMC 的 EPS 換成各模型最新版；(11) 機械與機器人同業倍數的敏感度低高案改用最新收盤（原停在 11 月 20 日收盤，基準不受影響）。
- rf、CRP 沿用較早取值（跨模型一致，逾期）。賣方平均目標價 {f0(inv('cons_tp'))}（14 位，2026-10-09 頁面，第 2 季決算前；當時股價 2,278）只作歷史對照。公司檔案中的外部數字未經本模型查核，不作依據。
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{n_names} 個名稱，不合規 0 個。
- 收支關卡公式檢查（補充工作單第 7 點）：{gct}；Val 頁另有逐格相加的核對列（應為 0）。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

{robust}

**讀法：** 現價為模型 FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍、每股淨資產的 {g(f"B{VR['pb']}"):.2f} 倍；公司 FY2026 事業利益計畫已上修兩次（1,700 → 1,800 → 1,850 億日圓），但上期進度只有四成、淨利進度 26%，下期偏重。**結論主要建立在 Assumed 與 Derived 輸入上**：各分部 FY2032 事業利益率、FY2027 起的分部成長率、資本支出與營運資金比率、同業倍數（重工同業只有兩家）與 CAPM 折現率；公司計畫本身是 Interested-party。機器人（線 2a 裝機年增 × 份額，加半導體向け自設成長）不是承重項。

## 估值（評價日 2026-09-30；目標時點＝股價日後 12 個月）
| 情境 | DCF（推到目標時點） | Comparable（P/E × NTM EPS） | 情境目標價 | 收支關卡（FY2026–30 FCF 扣股利，¥B） |
|---|---|---|---|---|
{scn}

- 加權目標價 **{f0(tp)} 日圓**（DCF {f0(dcf)}、Comparable {f0(cmp_)}），現價 {inv('px'):,.0f}（{RD['A2'].value.split('股價基準日 ')[1][:10]} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B {g(f"C{VR['gate']}"):,.1f}）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC）50%＋Comparable 50%（分部利益加權同業前瞻 P/E {inv('pe_mix'):.2f} 倍 × 各情境 NTM EPS）。相對倍數係數 1.00（未調整：缺歷史相對倍數）。子群中位數（純展示）：機器人與自動化 {g(f"B{VR['g1']}"):.1f} 倍、軸承、線性與綜合機械 {g(f"B{VR['g2']}"):.1f} 倍。
- 隱含前瞻 P/E（加權目標價 ÷ 情境 B NTM EPS）{g(f"B{VR['pe']}"):.1f} 倍；現行前瞻 P/E（現價 ÷ FY2026 公司計畫淨利每股）{inv('pe_self'):.2f} 倍。淨現金與投資（現金 − 有息負債 − 租賃代理 − 非支配 − 類債 × 0.7；其他金融資產 790 億日圓內容不明，不計）{D['B10'].value:,.1f}（十億日圓）。

## 營收與標準損益（情境 B，¥B；FY2023–25 實績、FY2026 公司計畫、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 航太系統 | {yr('B','seg_ae')} |
| 鐵道車輛 | {yr('B','seg_rs')} |
| 能源與船舶 | {yr('B','seg_es')} |
| 油壓機器 | {yr('B','s_hydr')} |
| 機器人（命題模組） | {yr('B','s_robo')} |
| 精密機械與機器人 | {yr('B','seg_pm')} |
| 動力運動與引擎 | {yr('B','seg_ps')} |
| 其他 | {yr('B','seg_ot')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利 | {yr('B','gp')} |
| 營業利益（事業利益） | {yr('B','op')} |
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 歸屬母公司淨利 | {yr('B','ni')} |
| EPS（日圓，分割後） | {yr('B','eps','{:,.0f}')} |
| FCFF | {yr('B','fcff')} |
| 自由現金流扣股利 | {yr('B','fcfad')} |
| 機器人占合併營收 | {yr('B','robsh','{:.1%}')} |

- FY2023 機器人子列未找到（列為「—」）；FY2023–25 的 FCFF 不計（營運資金歷史未填）。FY2026 分部事業利益計畫（億日圓）：航太 680、車輛 100、能源與船舶 750、精密機械與機器人 330（含和解金）、動力運動 300、其他 60、調整額 −370。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 機器人（命題模組）：對外營收＝前一年 × 分野別合計年增。半導體向け（FY2026 計畫 545 億日圓，占 42%）：FY2027 +30%／+15%／−10%、之後 +12%／+7%／+2%（A／B／C；自設）。其餘分野：線 2a 全球裝機年增（A＝高、B＝基準、C＝低）×（1＋份額與價格 +2%／0%／−3%）×（FY2027 循環偏離 +5%／0%／−10%）。
- 其他分部年增（A／B／C）：航太 FY2027 12%／8%／3%、之後 8%／5%／2%；能源與船舶 8%／5%／0%、之後 6%／4%／1%；油壓 8%／3%／−8%、之後 4%／2.5%／0%；動力運動 6%／3%／−4%、之後 4%／2.5%／0%；車輛 3%／1%／−3%；其他 2%／1%／−2%。
- 分部事業利益率由 FY2026 計畫線性收斂到 FY2032（A／B／C）：航太 12%／10.5%／8.5%（起點加回評價損）、車輛 6%／4.5%／3%、能源與船舶 17%／15.5%／12.5%、精密機械與機器人 11%／9%／5.5%（起點扣和解金）、動力運動 7.5%／6%／4%（起點扣關稅退還）、其他 5.5%／4.5%／3%；全社費用與消去 1.45% × 營收。情境 B 合併營業利益率 FY2027 {P[f"G{B_['opm']}"].value*100:.1f}%、FY2030 {P[f"J{B_['opm']}"].value*100:.1f}%、FY2032 {P[f"L{B_['opm']}"].value*100:.1f}%（公司目標 FY2027 8%、2030 年 10% 以上；模型低於公司目標）。
- 金融損益 −17、稅率 26%（歷史 15–21%，法定約 30.6%）；折舊 4.4%、資本支出 6.2%、營運資金 45% × 營收增量；配息率 30%（股利不低於前一年）。
- 折現：rf 2.817%（逾期）、β {inv('beta'):.3f}、ERP 5%、CRP 0.91%、kd＝rf＋0.5pt、g＝MIN(3%, rf)、RONIC＝WACC。評價日股數 {inv('sh_v'):.3f} 百萬股（轉換社債價外，不計入；全數轉換為 Sens 案）。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 航太、能源與船舶的 FY2032 利益率（mtgt_ae、mtgt_es）與全公司調整（madj） | 公司季度決算説明資料的分部事業利益；787 交機數、PW1100G 台數、防衛營收 |
| 資本支出與營運資金（fc_cx、fc_wc、stub_fcf） | 半期自由現金流、存貨與契約資產、有息負債與 Net D/E |
| 折現率（beta、wacc_adj） | 有息負債、公司債與轉換社債條件、股價 β |
| 同業 P/E（pe_hvy、w_hvy、pe_med） | 同業股價與各模型 EPS 改版；重工同業同日報價與共識 EPS（取得後替換） |
| 動力運動回升（mtgt_ps、gpsn） | 先進國二輪批售台數、美國關稅、品質問題處置 |
| 機器人（gsemn、gseml、shr、rcyc） | 機器人分野別營收（半導體向け上期 263 億日圓、通期計畫 545）、機器人受注、JARA 季度受注 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 敏感度（整本重算；Sens 頁；影響最大的 8 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f0(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁（含各案例的情境 B 收支關卡）；各案例估值評等出現「{'、'.join(rts)}」。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 2a：全球工業機器人裝機（含協作）2026–2032 低／基準／高（下游取數 ID `IR.inst.global.<年>.lo／base／hi`）→ In `inst_fy26`–`inst_fy32` 的情境 C／B／A，照取，只用年增率，只作用於機器人的非半導體分野；以日曆年對 3 月期會計年度。
- 與線模型不一致或線模型沒有的自設值：(1) `gsemn`、`gseml`（半導體向け機器人年增）——線 2a 沒有半導體設備用機器人變數；(2) `rcyc`（FY2027 循環偏離 +5%／0%／−10%）——線 2a 低情境沒有負成長年；(3) `shr`（份額與價格 +2%／0%／−3%）——線模型無個別廠商份額。
- 只作依據、未進公式：中國國產品牌占比 55%（`IR.share.china_domestic.2025`）、中國產量 1–9 月年增、JARA 2026 受注預測。每台售價與出貨台數未找到，機器人營收不拆台數 × 單價。線 2b（人形）未使用：公司未揭露人形機器人營收（未找到）。
- 多角化比重（實體 AI 分部占營收與占估值、評等由哪個分部決定）列在「對帳」頁末段。

## 檔案
- `build_khi.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`；結尾跑核對。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。
- 核對指令（repo 根目錄）：`python3 tools/in_layout/check_in_layout.py <xlsx>`、`python3 tools/sens_coverage/check_sens_coverage.py <xlsx> --require-keycol`、`python3 tools/model_governance/check_governance.py <xlsx>`、`python3 tools/model_governance/check_rating_gate.py <xlsx> --strict`、`python3 tools/model_governance/check_zero_rows.py <xlsx>`、`python3 tools/model_governance/check_cached_values.py <xlsx>`、`python3 tools/segment_check/check_segments.py physical_ai/khi`、`python3 tools/company_html/check_company_html.py physical_ai/khi`、`python3 tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`。

## 版本紀錄
- v0.1（2026-11-29）：初版；現價 1,529（11 月 20 日收盤，分割後）；加權目標價 2,011、上檔 +31.5%、估值評等 買進、投資建議 買進。換到 12 月 23 日收盤 1,943 時為 2,156、+11.0%、中立。
- v0.2（補修，12 月 25 日）：NSK 每股盈餘改讀現行 v0.2（92.3→79.5 日圓）、THK 418→418.5 日圓；8 家同業中位數不變，只有同業倍數敏感度的低案由 NSK 換成 THK。
- v0.2（2026-12-25）：修正同業選法、倍數期間、一次性項目、非營業資產、不二越分割口徑與期間股利；加權目標價 {f0(tp)}、上檔 {pc(up)}、估值評等 {g(f"B{VR['rt']}")}、投資建議 {g(f"B{VR['rec']}")}。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    OUT = main()
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE]):
        r = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], capture_output=True, text=True, cwd=ROOT)
        print("核對", cmd[0], "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
    # HTML 展示層：html.json → dist/<同名>.html，再跑兩支 HTML 核對
    HTML = OUT[:-5] + ".html"
    for cmd in ([os.path.join(HERE, "gen_html_json.py"), OUT], [os.path.join(ROOT, "tools/company_html/build_company_html.py"), HERE],
                [os.path.join(ROOT, "tools/company_html/check_company_html.py"), HERE], [os.path.join(ROOT, "tools/company_html/check_layout_v13.py"), HTML, "--xlsx", OUT]):
        r = subprocess.run([sys.executable] + cmd, capture_output=True, text=True, cwd=ROOT)
        print("執行", os.path.basename(cmd[0]), "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
