# 大聯大控股（3702.TW）個股模型 v0.1.0（AI 供應鏈 Project；提議新次產業「電子通路」；工作單 docs/workorders/20261207_新增兩家_大聯大_高力.md）
# 用法：python3 wpg/build_wpg.py raw.xlsx ；再以 LibreOffice headless 重算。金額：十億新台幣（NT$B）；股數：十億股；EPS 與股價：新台幣。
# 結構：README、In、Hist、Q、PL、DCF、Val、RevDCF、Sens、Recon、Coord、Sources（骨架比照 abb/build_abb.py；台股欄位比照 liteon/）。
# 資料：wpg/docs/20261207_資料蒐集筆記.md（多數為媒體或資料商轉述，來源等級 2）；現價錨點 2026-11-20 收盤（markets/invest_map/data/closes_extra_20261207_new2.csv）。
# 本模型不讀上游三層基準（通路商的營收是轉手量，無對應的上游市場值；見 Coord 頁）。
# 環境變數：WPG_OVERRIDE＝"鍵=@lo;鍵=@hi;鍵=數值"（敏感度快照用；@lo／@hi＝In 頁敏感度低／高欄）；WPG_SNAP＝1（不讀 sens.json）。
import csv, json, os, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(ROOT, "tools"))
import fcff_dcf as FD  # noqa: E402

VER, BUILD_DATE, PX_DATE = "v0.2", "2026-12-24", "2026-11-20"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7"); KEY = PatternFill("solid", fgColor="FFF2CC")
SUB = PatternFill("solid", fgColor="EDEDED")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YEARS = list(range(2025, 2033)); YC = {y: get_column_letter(3 + i) for i, y in enumerate(YEARS)}   # PL：C=FY2025 … J=FY2032
FY_X = list(range(2027, 2033))
NOTE_F = "wpg/docs/20261207_資料蒐集筆記.md"

OVR = {}
for kv in os.environ.get("WPG_OVERRIDE", "").split(";"):
    if "=" in kv:
        k, v = kv.split("=", 1); OVR[k.strip()] = v.strip()

wb = openpyxl.Workbook()
def defname(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
def hdr(ws, row, labels):
    for j, h in enumerate(labels, 1):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR

# ---------------- 價格（只讀投資地圖收盤價 CSV） ----------------
CSV_F = os.path.join(ROOT, "markets/invest_map/data/closes_extra_20261207_new2.csv")
def close(sym, date=PX_DATE):
    for r in csv.DictReader(open(CSV_F, encoding="utf-8")):
        if r["symbol"] == sym and r["date"] == date: return round(float(r["close"]), 6)
    raise KeyError((sym, date))
PX = close("3702.TW"); PX_1204 = round(close("3702.TW", "2026-12-04"), 2)
assert (PX, PX_1204) == (77.5, 80.6), (PX, PX_1204)

# =============================================================== In
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，敏感度低 D、敏感度高 F；低／高只用於 Sens 頁，一次動一個參數，不進目標價）。金額：十億新台幣（NT$B）；股數：十億股；EPS 與股價：新台幣。"
IN["A2"] = ("標記：Verified（公司文件、交易所資料，含資料商轉載的財報數字）／Interested-party（寫明是誰並填來源誘因）／Analogy／Assumed（一律給低／高區間）／Derived（寫明換算）。"
            "來源等級：多數數字經媒體或資料商轉述（等級 2），未讀到公開資訊觀測站全文；出處見 " + NOTE_F + "。")
hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因", "說明"])
FMT = {"%": "0.0%", "pt": "0.00%", "x": "0.00", "NT$B": "#,##0.000", "十億股": "0.000", "NT$": "#,##0.00", "年": "0.00", "權重": "0%"}
IR = {"r": 4}
def sec(title):
    IN.cell(IR["r"], 1, title).font = BOLD; IR["r"] += 1
def ov(key, lo, base, hi):
    if key in OVR:
        v = OVR[key]; return {"@lo": lo, "@hi": hi}.get(v, None) if v in ("@lo", "@hi") else float(v)
    return base
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
def inrow(key, item, unit, lo, base, hi, tag, src, inc="—", note="", yellow=False):
    key, item, unit, lo, base, hi, tag, src = _tdb.own_row((key, item, unit, lo, base, hi, tag, src), __file__)
    r = IR["r"]; b = ov(key, lo, base, hi)
    if b is None: b = base
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for col, v in ((4, lo), (5, b), (6, hi)):
        if v is None: continue
        c = IN.cell(r, col, v)
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
        if unit in FMT: c.number_format = FMT[unit]
    IN.cell(r, 7, tag); IN.cell(r, 8, src); IN.cell(r, 9, inc if tag == "Interested-party" else "—"); IN.cell(r, 10, note)
    defname(key, f"In!$E${r}")
    if lo is not None: defname(key + "_lo", f"In!$D${r}")
    if hi is not None: defname(key + "_hi", f"In!$F${r}")
    if yellow:
        for cc in range(1, 11): IN.cell(r, cc).fill = KEY
    IR["r"] += 1
MEDIA_INC = "媒體轉述的公司股利資訊（chinatimes）：媒體轉述未經查核；公司股利決議為預期管理"
SELL = "賣方分析師：評等與交易業務誘因，目標價與預估傾向跟隨股價"
MGMT = "公司管理層口頭陳述（法說會，經媒體轉述）：股價與市場預期管理誘因，未經查核、可能偏樂觀"
GUIDE = "公司財測：預期管理誘因，口徑由公司定義"

# --- A. 股價與市場 ---
sec("A. 股價與市場對照（股價只取 markets/invest_map/data 收盤價 CSV；賣方數字只作對照）")
inrow("px", "股價（2026-11-20 收盤）", "NT$", None, PX, None, "Verified",
      "Yahoo Finance 日線收盤 2026-11-20（markets/invest_map/data/closes_extra_20261207_new2.csv；GitHub Actions yfinance）：3702.TW 77.5",
      note=f"2026-12-04 收盤 {PX_1204}（同一 CSV；只作 README 註記，不進估值）")
inrow("cons_tp", "賣方目標價（單一券商：摩根士丹利 2026-11-23，中立）", "NT$", None, 79.0, None, "Interested-party",
      "摩根士丹利 2026-11-23（媒體轉述）：降評為中立，目標價 160 → 79；2028 EPS 下修 25%", SELL, "市場共識目標價未取得；本列只有一家券商，Val 頁標為「賣方目標價（單一券商）」")
inrow("cons_eps26", "賣方 FY2026 EPS（摩根士丹利 2026-08-18）", "NT$", None, 12.82, None, "Interested-party", "摩根士丹利 2026-08-18（媒體轉述）：2026 年 12.82、2027 年 12.51、2028 年 13.18", SELL, "早於 3Q26 財報；前三季實績 EPS 已 14.42")
inrow("cons_eps27", "賣方 FY2027 EPS（摩根士丹利 2026-08-18）", "NT$", None, 12.51, None, "Interested-party", "同上", SELL, "2026-11-23 降評時 2028 EPS 再下修 25%（新值未取得）")
inrow("cons_eps28", "賣方 FY2028 EPS（摩根士丹利 2026-08-18）", "NT$", None, 13.18, None, "Interested-party", "同上", SELL)
inrow("brk_eps26", "賣方 FY2026 EPS（未具名券商投顧 2026-11-19）", "NT$", None, 19.73, None, "Interested-party", "未具名券商投顧 2026-11-19（媒體轉述）：EPS 2026 年 19.73、2027 年 20.94；現金股利 2026 年 9 元、2027 年 10 元", SELL)
inrow("brk_eps27", "賣方 FY2027 EPS（未具名券商投顧 2026-11-19）", "NT$", None, 20.94, None, "Interested-party", "同上", SELL)
# --- B. 目標價規則 ---
sec("B. 目標價規則（黃底＝Assumed，判斷參數可改）")
for s_, w_ in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inrow(f"tp_w{s_}", f"目標價情境權重 {s_}（{SCN[s_]}）", "權重", None, w_, None, "Assumed", "工作單預設 A 0.3／B 0.5／C 0.2", note="三者合計應為 100%", yellow=True)
inrow("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "權重", 0.3, 0.5, 0.7, "Assumed", "規格預設 DCF／Comparable 各半；工作單：背離時照規格揭露，不得自行改權重", note="Sens 低／高＝0.3／0.7", yellow=True)
inrow("w_pb", "Comparable 內同業 P/B 法的權重；其餘為同業前瞻 P/E 法", "權重", 0.0, 0.5, 1.0, "Assumed", "工作單：Comparable 用同業 P/E 與 P/B；兩法各半為本模型預設", note="Sens 低＝只用 P/E、高＝只用 P/B；列入 README 判斷題", yellow=True)
inrow("pe_adj", "同業前瞻 P/E 中位數的調整（Sens 用；基準 0）", "x", -1.0, 0.0, 1.0, "Assumed", "Sens：同業中位數 −1／＋1 倍", note="同業只有三檔有前瞻 P/E，且報價日不同，中位數不穩")
inrow("rel_k", "相對倍數調整係數（本公司 ÷ 同業的歷史倍數比）", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺 tools/data fwd_mult_hist.csv 的 3702、3036、8112、ARW、AVT 五檔前瞻倍數歷史）",
      note="原則 18：承重項，列 README 判斷題；Comparable 兩法皆乘本值")
# --- C. 營收分部 ---
sec("C. 營收分部（產品線：記憶體／非記憶體；公司揭露的產品別比重 × 營收；FY2027 起為情境推導）")
inrow("mem_25", "FY2025 記憶體占營收", "%", 0.22, 0.25, 0.28, "Interested-party", "chinatimes 2026-11-19（法說會轉述）：記憶體占比歷史約 25%", MGMT, "FY2025 年度產品別比重未取得；區間為本模型假設")
inrow("mem_q1", "1Q26 記憶體占營收", "%", 0.40, 0.45, 0.50, "Assumed", "1Q26 產品別記憶體比重未取得（筆記只有「被動／電磁／連接器 45%、核心元件 23%」口徑不明）；介於 FY2025 約 25% 與 2Q26 54% 之間", note="只影響 FY2026 分部拆分，不影響合併營收")
inrow("mem_q2", "2Q26 記憶體占營收", "%", None, 0.54, None, "Interested-party", "2Q26 法說會轉述：記憶體 54%、核心元件 18%、被動元件 9%", MGMT)
inrow("mem_q3", "3Q26 記憶體占營收", "%", None, 0.58, None, "Interested-party", "chinatimes 2026-11-19（3Q26 法說會轉述）：記憶體 58%（歷史約 25%）；運算相關（含伺服器）52%", MGMT)
inrow("mem_q4", "4Q26 記憶體占營收", "%", 0.54, 0.57, 0.60, "Assumed", "沿 3Q26 58% 小降；4Q26 財測未分產品別", note="只影響 FY2026 分部拆分")
inrow("g_mem_27", "記憶體產品線營收年增 FY2027（情境 B）", "%", -0.50, -0.30, -0.10, "Assumed",
      "摩根士丹利 2026-11-23：記憶體循環近高點（Interested-party）；FY2026 記憶體營收約為 FY2025 的近四倍（Q 頁）", note="判斷題 2：FY2026 為記憶體缺貨高基期，FY2027 起正常化")
inrow("g_mem_28", "記憶體產品線營收年增 FY2028（情境 B）", "%", -0.30, -0.15, 0.0, "Assumed", "同上：循環下行第二年")
inrow("g_mem_lr", "記憶體產品線營收年增 FY2029–FY2032（情境 B）", "%", 0.0, 0.02, 0.05, "Assumed", "正常化後隨半導體通路長期成長")
inrow("g_nm_27", "非記憶體產品線營收年增 FY2027（核心元件、類比、分立、被動等）", "%", 0.0, 0.05, 0.10, "Assumed",
      "FY2026 非記憶體約 +9%（Q 頁 Derived）；3Q26 運算相關（含伺服器）占 52%（公司，Interested-party）", note="AI 伺服器 CPU、周邊料件轉手量")
inrow("g_nm_28", "非記憶體產品線營收年增 FY2028", "%", 0.02, 0.06, 0.10, "Assumed", "同上")
inrow("g_nm_lr", "非記憶體產品線營收年增 FY2029–FY2032", "%", 0.02, 0.04, 0.06, "Assumed", "長期電子零組件通路成長")
inrow("dg_up", "情境 A：FY2027–FY2028 兩產品線營收年增加幅", "pt", 0.03, 0.05, 0.07, "Assumed", "Assumed（情境定義：記憶體缺貨延長、AI 伺服器料件放量）")
inrow("dg_dn", "情境 C：FY2027–FY2028 兩產品線營收年增減幅", "pt", 0.07, 0.10, 0.15, "Assumed", "Assumed（情境定義：記憶體價格反轉、消費需求弱）")
inrow("ai_pct", "AI 直接曝險占營收（只作對照，不進模型）", "%", 0.10, 0.20, 0.30, "Assumed",
      "公司只揭露「運算相關（含伺服器）52%」（3Q26）與「運算／伺服器 45%」（2Q26），兩者都不是 AI 直接曝險；通路商的 AI 曝險是轉手量，不是附加價值",
      note="只作對照，不進模型（README、Recon 引用）")
# --- D. 利潤 ---
sec("D. 利潤率、業外、稅與股數（FY2027 起；FY2026 為前三季實績加 4Q26 財測）")
inrow("gm_f", "毛利率（FY2027 起）", "%", 0.038, 0.042, 0.046, "Assumed", "FY2025 3.96%；1Q26 4.49%、2Q26 4.43%、3Q26 4.42%；4Q26 財測 4.35–4.55%", note="只影響損益表分項（營業利益由營業利益率推得），目標價不變為預期")
inrow("opm_27", "營業利益率 FY2027（情境 B）", "%", 0.020, 0.023, 0.026, "Assumed", "FY2025 2.00%；1Q26 2.68%、2Q26 2.62%、3Q26 2.84%；4Q26 財測 3.04–3.12%（記憶體缺貨期的高點）", note="FY2028 取 FY2027 與長期值的平均")
inrow("opm_lr", "營業利益率 FY2029–FY2032（長期；情境 B）", "%", 0.017, 0.021, 0.025, "Assumed", "FY2025 2.00%（記憶體缺貨前）；通路商營業利益率長期約 2%", note="判斷題 2 的另一半：利潤率回到正常化水準")
inrow("dm_up", "情境 A：營業利益率加幅", "pt", 0.001, 0.002, 0.003, "Assumed", "Assumed（情境定義）")
inrow("dm_dn", "情境 C：營業利益率減幅（含庫存跌價與呆帳）", "pt", 0.003, 0.004, 0.005, "Assumed", "Assumed（情境定義：記憶體價格反轉時的庫存跌價與信用風險）")
inrow("nop_pct", "業外淨額占營收（負值＝淨支出；主要為融資成本）", "%", -0.0045, -0.0030, -0.0015, "Assumed",
      "3Q26：歸屬淨利 10.390 ÷ 淨利 ÷ 稅前 0.78 − 營業利益 14.496 ≈ −1.18，占營收 −0.23%；短期借款 209.2 十億元、借款約 2/3 為美元（筆記）",
      note="融資成本口徑互相矛盾（歷史約占營收 0.25%；另一說峰值 0.9–1%），3Q26 稅前與利息費用未取得；區間 Assumed")
inrow("nir", "歸屬母公司淨利 ÷ 稅前（含所得稅與非控制權益）", "%", 0.74, 0.78, 0.82, "Assumed", "台灣營所稅 20%；非控制權益 2026-09-30 帳面 3.444 十億元（小）；稅前與所得稅實績未取得", note="FY2025 與 FY2026 稅前亦以本值反推（Derived）")
inrow("sh_g", "股數年變動（FY2027 起）", "%", 0.0, 0.0, 0.02, "Assumed", "無庫藏股；第四次無擔保可轉債已於 2026-11-05 掛牌（見 In 頁債務列 J 欄），若轉換股數最多約增 2%", note="只影響 EPS 與 Comparable；DCF 用評價用股數")
# --- E. 4Q26 ---
sec("E. FY2026 第四季（公司財測，2026-11-17 法說；匯率假設 32.5）")
inrow("q4_rev", "4Q26 營收（財測中點）", "NT$B", 480.0, 505.0, 530.0, "Interested-party", "公司 4Q26 財測（2026-11-17 法說，媒體轉述）：營收 480,000–530,000 百萬元", GUIDE)
inrow("q4_gm", "4Q26 毛利率（財測中點）", "%", 0.0435, 0.0445, 0.0455, "Interested-party", "公司 4Q26 財測：毛利率 4.35–4.55%", GUIDE)
inrow("q4_opm", "4Q26 營業利益率（財測中點）", "%", 0.0304, 0.0308, 0.0312, "Interested-party", "公司 4Q26 財測：營業利益率 3.04–3.12%", GUIDE)
inrow("q4_ni", "4Q26 歸屬母公司淨利（財測中點）", "NT$B", 8.976, 9.572, 10.168, "Interested-party", "公司 4Q26 財測：稅後 8,976–10,168 百萬元、EPS 5.13–5.81", GUIDE)
inrow("sh_q", "3Q26 流通股數（十億股；＝3Q26 歸屬淨利 ÷ EPS）", "十億股", None, "=10.390/5.96", None, "Derived", "3Q26 歸屬淨利 10,390 百萬元 ÷ EPS 5.96（筆記）＝1,743 百萬股；股本 17,514 百萬元（約 1,751 百萬股）、庫藏股 0", note="4Q26 EPS 與 FY2027 股數起點")
# --- F. 標準版 DCF ---
P = dict(date="2026-12-31", ccy="NT$", amt="NT$B", shu="十億股",
         rf=(0.0198, "Trading Economics「Taiwan 10Y Bond Yield」：2026-11-04 1.98%（與光寶科、台達電模型同值）", "經濟日報 2026-08-21：Bloomberg 經濟學家預期下半年接近 2%", "無風險利率（台灣 10 年期公債殖利率）"),
         rf_us=(0.05, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（與光寶科模型同值）", "只用於 Sens「美元口徑折現」"),
         beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Interested-party",
                     "β＝β_u 依本公司市值 D／E 重新加槓桿；β_u 由摩根士丹利使用的 β 1.34 以現行 D／E 去槓桿後 Blume 調整；自算產業 β 沒有通路商群組",
                     "Sens：β_u ± 0.3 各自重新加槓桿；建議新增通路商 β 群組（README）"),
         crp=(0.0078, "Verified", "Damodaran「Country Default Spreads and Risk Premiums」2026-01-05 版：Taiwan Country Risk Premium 0.78%（與光寶科模型同值）", "非美國市場 ERP＝5%＋國家風險溢酬（個股 DCF 標準規格）"),
         kd=(0.044, "Assumed", "借款約 2/3 為美元（筆記）：美元短期借款約 5.5%（美國 10 年期 5.00%＋利差）× 2/3 ＋ 新台幣約 2.2% × 1/3 ≈ 4.4%", "借款利率附註未取得；負債占資本約七成，WACC 對本值敏感；Sens 3.3%／5.5%（新台幣為主／美元為主）"),
         tax_w=(0.20, "Assumed", "台灣營所稅 20%；有效稅率實績未取得", "Sens 17%／25%（含海外子公司稅率差的區間，Assumed）"),
         debt=("=209.222+31.160+44.799+9.980", "Verified", "大聯大 115 年第 3 季合併財報（官方 PDF，Gemini 留存）資產負債表 p.7：短期借款 209,222＋一年內到期長期借款 31,160（附註六（十九），表列其他流動負債）＋長期借款 44,799＋應付短期票券面額 9,980（附註六（十七）；帳面 9,972＝面額 − 未攤銷折價 8；v0.1.1 補列）百萬元；應付公司債 0", "1Q26 應付公司債 5,310，3Q26 為 0：第二、三次可轉債 2026-07-24、交換公司債 2026-08-08 收回（115Q3 附註六（十八））"),
         lease=("=0.401+2.094", "Verified", "富邦 e-Broker 2026-09-30：租賃負債流動 401＋非流動 2,094 百萬元", "—"),
         cash=(57.763, "Verified", "富邦 e-Broker 2026-09-30：現金及約當現金 57,763 百萬元", "受限現金與質押定存未拆出（附註未取得）"),
         inv=(21.924, "Verified", "富邦 e-Broker 2026-09-30：長期投資 21,924 百萬元（帳面）", "組成（權益法、金融資產）未拆；Sens 設 0"),
         mi=("=3.444+pref_v", "Derived", "非控制權益 3,444 百萬元（富邦 e-Broker 2026-09-30）＋特別股請求額 pref_v（見下列）", "特別股已全數收回（pref_v＝0；v0.1.1 依官方財報更正）"),
         sh=("=sh_q", "Derived", "3Q26 歸屬淨利 ÷ EPS＝1,743 百萬股（約當期加權）；期末股本約 1,751 百萬股、庫藏股 0；差距 0.5%（< 1%），依規格 3a 用稀釋加權", "可轉債未計：第四次無擔保可轉債（總面額上限 150 億元、票面 0%）2026-10-08 申報生效、2026-11-05 掛牌（大聯大 115 年第 3 季合併財報（官方 PDF，Gemini 留存）附註六（十八）5）；在資產負債表日後發行、募得款用於償還銀行借款（淨負債大致不變），轉換價格未取得，股數不計稀釋"),
         fc_da=(0.0008, 0.0012, 0.0016, "Assumed", "折舊攤銷實績未取得（現金流量表未取得）；通路商輕資產，約占營收 0.1%", "—"),
         fc_cx=(None, 0.0015, None, "Assumed", "資本支出實績未取得；倉儲與系統投資約占營收 0.15%", "—"),
         fc_cx_ss=(0.0015, "Assumed", "長期穩態同近期；須 ≥ 折舊 ×（1＋g）", "—"),
         fc_wc=(0.16, 0.19, 0.21, "Derived", "淨營運資金（應收帳款及票據＋存貨 − 應付帳款及票據）÷ 營收：FY2025 約 0.19、1Q26 約 0.18（筆記）；2026-09-30 為 337.9＋276.1 − 284.8＝329.2 ÷ 3Q26 年化營收 2,040＝0.16", "判斷題 3：0.18–0.21；營收下滑時營運資金釋出現金"),
         stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src="富邦 e-Broker 合併資產負債表 2026-09-30（資料商轉載）",
                   frac=("=(DATE(2026,12,31)-DATE(2026,9,30))/365", "Derived", "＝(2026-12-31 − 2026-09-30) ÷ 365", "stub FCFF 用 Q 頁 4Q26 模型數"),
                   div=(0.0, "Assumed", "4Q26 無已宣告股利或買回（未找到）", "—")),
         dps=(3.80, "Interested-party", "FY2025 普通股現金股利每股 3.80 元：chinatimes 2026-05-12（https://wantrich.chinatimes.com/news/20260512900619-420101；媒體轉述，來源等級 2）", "規格 3a：最近一次已發放年度現金股利；以每股金額直接採用（總額 ÷ 評價用股數未另算）"))
dcf_rows = FD.in_rows(P)
LOHI = {"inv_v": (0.0, 21.924), "kd": (0.033, 0.055), "tax_w": (0.17, 0.25), "fc_cx_d": (-0.001, 0.001)}
sec("F. 特別股與 β")
inrow("pref_v", "特別股請求額（甲種特別股已全數收回；無乙種）", "NT$B", 0.0, 0.0, 0.0, "Verified",
      "大聯大 115 年第 3 季合併財報（官方 PDF，Gemini 留存）附註六（二十三）4：甲種特別股 200,000 仟股於 2024-12-27（減資基準日）全數收回、2025-01-22 完成變更登記；114 年度財報權益變動表特別股股本 2024-12-31、2025-12-31 皆為 0；115Q3 財報股本只有普通股，未見乙種特別股",
      note="v0.1.1 由 3.0（Assumed，未贖回）改為 0（Gemini G-A01R2 第 11 批 A02-wpg-02）")
inrow("beta_de", "債務與租賃 ÷ 權益市值（β 重新加槓桿用；＝(債務＋租賃) ÷ (現價 × 股數)）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "In 頁債務、租賃、現價與股數")
inrow("beta_du", "β_u 敏感度幅度（± ）", "x", None, 0.3, None, "Assumed", "規格預設 ±0.3")
inrow("beta_2", "原始 β 第二來源：Yahoo Finance／stockanalysis「Beta (5Y Monthly)」", "x", None, 0.05, None, "Interested-party",
      "Yahoo Finance 3702.TW 頁（快取 2026-10-21）與 stockanalysis 3702 統計頁（快取 2026-10-25）皆為 0.05（同一資料供應鏈，視為一個來源；未說明是否調整）", "資料商：統計估計，未經查核；月報酬迴歸 R² 未揭露",
      "判斷題：0.05 對負債占資本約七成的通路商不可信（近零 β），基準不納入；Sens「β 取兩來源 Blume 中位數」案例")
inrow("beta_mix", "β 第二來源納入比例（0＝只用摩根士丹利；1＝兩來源 Blume 調整後中位數）", "x", 0.0, 0.0, 1.0, "Assumed",
      "規格：β 取兩來源 Blume 調整後中位數；第二來源 0.05 判為異常，基準 0（判斷題）", note="Sens 高＝1：原始 β 取 1.34 與 0.05 的平均，再去槓桿與 Blume")
inrow("beta_u", "β_u（無槓桿）＝0.67 × 原始 β ÷ (1＋(1−稅)×D／E)＋0.33（先去槓桿、再 Blume 調整，與全體個股同一順序）", "x", None, "=0.67*(1.34*(1-beta_mix/2)+beta_2*beta_mix/2)/(1+(1-tax_w)*beta_de)+0.33", None, "Interested-party",
      "摩根士丹利 2026-11-23 報告使用 β 1.34（ke 9.5%；媒體轉述），以現行 D／E 去槓桿後再 Blume 調整；第二來源見 beta_2", SELL,
      "v0.2 更正：前版先 Blume 再去槓桿，得 0.47，低於同業中位數，與 docs/plan/自算產業β 的規定順序相反。交叉核對：大聯大 0.05、文曄 0.25、Avnet 1.08、Arrow 1.17（stockanalysis 5 年月 β，2026-10）各自去槓桿後約 0.02／0.21／0.80／1.01，中位數 0.50，Blume 後 0.67；不含大聯大自身則 0.86。1.34 是否已調整無法查證")
for it in dcf_rows:
    if it[0] == "sec":
        sec(it[1]); continue
    key, lab, unit, lo, b, hi, tag, s1, s2 = it
    if key in ("beta_de",): continue
    if key in LOHI: lo, hi = LOHI[key]
    inc_ = {"dps_tgt": MEDIA_INC, "beta": SELL + "；資料商 β 為統計估計，未說明是否已調整"}.get(key, SELL if tag == "Interested-party" else "—")
    inrow(key, lab, unit, lo, b, hi, tag, s1, inc_, s2, yellow=key in FD.JUDG)
IN.freeze_panes = "D4"
for col, w in zip("ABCDEFGHIJ", [12, 62, 9, 10, 11, 10, 15, 80, 40, 60]): IN.column_dimensions[col].width = w

# =============================================================== Hist
H = wb.create_sheet("Hist")
H["A1"] = "Hist — 季度與年度實績（十億新台幣；EPS 為新台幣）。數字經媒體與資料商轉述（來源等級 2），出處見 " + NOTE_F + "；公開資訊觀測站原文未取得。"
hdr(H, 3, ["項目", "1Q25", "2Q25", "3Q25", "4Q25", "FY2025", "1Q26", "2Q26", "3Q26", "標記", "來源", "來源誘因", "說明"])
HR = {}
QS = {"rev": (248.834, 250.452, 244.467, 255.356, 316.500, 456.211, 509.996), "gp": (9.253, 9.560, 9.855, 10.871, 14.203, 20.197, "=I4*0.0442"),
      "oi": (4.284, 4.906, 5.350, 5.430, 8.471, 11.954, 14.496), "ni": (1.898, 1.761, 3.178, 2.843, 5.549, 8.620, 10.390), "eps": (1.10, 0.83, 1.83, 1.64, 3.18, 4.93, 5.96)}
LAB = {"rev": "營收", "gp": "毛利", "oi": "營業利益", "ni": "歸屬母公司淨利", "eps": "EPS（元）"}
for i, k in enumerate(("rev", "gp", "oi", "ni", "eps")):
    r = 4 + i; HR[k] = r; H.cell(r, 1, LAB[k])
    for j, v in enumerate(QS[k]):
        col = "BCDEGHI"[j]; c = H[f"{col}{r}"]; c.value = v; c.number_format = "0.00" if k == "eps" else "#,##0.000"
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    H[f"F{r}"] = f"=SUM(B{r}:E{r})"; H[f"F{r}"].number_format = "0.00" if k == "eps" else "#,##0.000"
    H.cell(r, 10, "Verified"); H.cell(r, 11, "季度損益（資料商與媒體轉述；" + NOTE_F + "「季度歷史」表）"); H.cell(r, 12, "—")
H.cell(HR["gp"], 13, "3Q26 毛利＝營收 × 毛利率 4.42%（公司公布毛利率，Derived）")
H.cell(HR["eps"], 13, "FY2025 EPS＝資料商四季加總 5.40；官方 114 年度財報（綜合損益表 p.13）歸屬母公司淨利 10,105 百萬元、基本 EPS 5.77、稀釋 5.59。差額約 0.424 十億元與 2025-04 公告的甲種特別股股利相近，但甲種特別股已於 2024-12-27 收回，官方 5.77 即普通股口徑；v0.1.0 稱 5.77 未扣特別股股息有誤（v0.1.1 更正說明，四季資料待改用官方季報）")
r = 10; H.cell(r, 1, "毛利率"); H.cell(r + 1, 1, "營業利益率"); H.cell(r + 2, 1, "淨利 ÷ 營業利益")
for col in "BCDEFGHI":
    H[f"{col}{r}"] = f"={col}{HR['gp']}/{col}{HR['rev']}"; H[f"{col}{r + 1}"] = f"={col}{HR['oi']}/{col}{HR['rev']}"; H[f"{col}{r + 2}"] = f"={col}{HR['ni']}/{col}{HR['oi']}"
    for rr in (r, r + 1, r + 2): H[f"{col}{rr}"].number_format = "0.00%"
for rr in (r, r + 1, r + 2): H.cell(rr, 10, "Derived"); H.cell(rr, 11, "上列換算"); H.cell(rr, 12, "—")
HR.update(gm=r, opm=r + 1)
H.cell(14, 1, "營運資金與借款（季末；十億新台幣）").font = BOLD
hdr(H, 15, ["項目", "4Q25", "1Q26", "2Q26", "3Q26", "", "", "", "", "標記", "來源", "來源誘因", "說明"])
for i, (lab, vals) in enumerate((("應收帳款及票據", (165.488, 214.794, 294.803, 337.929)), ("短期借款", (103.269, 131.687, 168.519, 209.222)))):
    rr = 16 + i; H.cell(rr, 1, lab); HR[("ar_q", "stb_q")[i]] = rr
    for j, v in enumerate(vals):
        c = H.cell(rr, 2 + j, v); c.font = BLUE; c.number_format = "#,##0.000"
    H.cell(rr, 10, "Verified"); H.cell(rr, 11, "富邦 e-Broker 合併資產負債表（季；資料商轉載）"); H.cell(rr, 12, "—")
H.cell(19, 1, "資產負債表 2026-09-30（十億新台幣）").font = BOLD
hdr(H, 20, ["項目", "2026-09-30", "", "", "", "", "", "", "", "標記", "來源", "來源誘因", "說明"])
BS = [("cash", "現金及約當現金", 57.763), ("ar", "應收帳款及票據", 337.929), ("invt", "存貨", 276.146), ("ap", "應付帳款及票據", 284.803),
      ("stb", "短期借款", 209.222), ("cltd", "一年內到期長期負債", 31.160), ("ltb", "長期銀行借款", 44.799), ("bond", "應付公司債", 0.0),
      ("lsc", "租賃負債（流動）", 0.401), ("lsn", "租賃負債（非流動）", 2.094), ("lti", "長期投資", 21.924), ("ta", "總資產", 767.461), ("tl", "總負債", 655.492),
      ("eq", "歸屬母公司權益", 108.525), ("nci", "非控制權益", 3.444), ("capst", "普通股股本", 17.514), ("stn", "應付短期票券（面額；115Q3 官方財報附註六（十七））", 9.980)]
for i, (k, lab, v) in enumerate(BS):
    rr = 21 + i; HR[k] = rr; H.cell(rr, 1, lab); c = H.cell(rr, 2, v); c.font = BLUE; c.number_format = "#,##0.000"
    H.cell(rr, 10, "Verified"); H.cell(rr, 11, "115 年第三季官方合併財報附註六（十七）" if k == "stn" else "富邦 e-Broker 合併資產負債表 2026-09-30（資料商轉載）"); H.cell(rr, 12, "—")
rr = 21 + len(BS); HR["nwc"] = rr
H.cell(rr, 1, "淨營運資金（應收＋存貨 − 應付）"); H.cell(rr, 2, f"=B{HR['ar']}+B{HR['invt']}-B{HR['ap']}").number_format = "#,##0.000"; H.cell(rr, 10, "Derived"); H.cell(rr, 11, "上列換算"); H.cell(rr, 12, "—")
rr += 1; HR["nwcr"] = rr
H.cell(rr, 1, "淨營運資金 ÷ 3Q26 年化營收"); H.cell(rr, 2, f"=B{HR['nwc']}/(I{HR['rev']}*4)").number_format = "0.0%"; H.cell(rr, 10, "Derived"); H.cell(rr, 11, "上列 ÷（3Q26 營收 × 4）"); H.cell(rr, 12, "—")
rr += 2; H.cell(rr, 1, "2026 月營收（十億新台幣）").font = BOLD; rr += 1
hdr(H, rr, ["月份", "1 月", "2 月", "3 月", "4 月", "5 月", "6 月", "7 月", "8 月", "標記", "來源", "來源誘因", "說明"]); rr += 1
H.cell(rr, 1, "月營收")
for j, v in enumerate((95.168, 79.684, 141.648, 127.338, 138.024, 192.916, 146.096, 142.238)):
    c = H.cell(rr, 2 + j, v); c.font = BLUE; c.number_format = "#,##0.000"
H.cell(rr, 10, "Verified"); H.cell(rr, 11, "公司月營收公告（媒體轉述；" + NOTE_F + "）"); H.cell(rr, 12, "—")
H.cell(rr, 13, "9 月單月未取得（兩種推法約 219.6 與 221.7，自結月營收與季報有差）；10 月 149.296（月減 32.0%、年增 79.0%）；11 月約 12-10 公布"); HR["mrev"] = rr
rr += 1; H.cell(rr, 1, "10 月營收"); c = H.cell(rr, 2, 149.296); c.font = BLUE; c.number_format = "#,##0.000"; H.cell(rr, 10, "Verified"); H.cell(rr, 11, "公司 10 月營收公告（媒體轉述）"); H.cell(rr, 12, "—"); HR["oct"] = rr
H.column_dimensions["A"].width = 40
for c, w in zip("BCDEFGHIJKLM", [11] * 8 + [10, 60, 8, 60]): H.column_dimensions[c].width = w
HC = lambda key, col="B": f"Hist!${col}${HR[key]}"

# =============================================================== Q
Q = wb.create_sheet("Q")
Q["A1"] = "Q — FY2026 錨點：1Q26–3Q26 為公司實績（媒體與資料商轉述），4Q26 為公司財測中點（In 頁 E 節）。金額：十億新台幣。"
Q["A2"] = "產品別：記憶體占比 2Q26 54%、3Q26 58% 為公司法說轉述（Interested-party）；1Q26、4Q26 為本模型假設（In 頁 C 節）。稅前未揭露，以 In 頁 nir 反推（Derived）。"
hdr(Q, 4, ["項目", "1Q26A", "2Q26A", "3Q26A", "4Q26E（財測中點）", "FY2026E", "標記", "來源", "來源誘因", "說明"])
QR = {}
def qrow(key, lab, vals, f="sum", tag="Verified", src="Hist 頁（季度損益）", fmt="#,##0.000", note=""):
    r_ = Q.max_row + 1; QR[key] = r_; Q.cell(r_, 1, lab)
    for col, v in zip("BCDE", vals):
        if v is None: continue
        cc = Q[f"{col}{r_}"]; cc.value = v; cc.number_format = fmt
    if f == "sum": Q[f"F{r_}"] = f"=SUM(B{r_}:E{r_})"
    elif f: Q[f"F{r_}"] = f
    Q[f"F{r_}"].number_format = fmt
    Q.cell(r_, 7, tag); Q.cell(r_, 8, src); Q.cell(r_, 9, "—"); Q.cell(r_, 10, note)
hq = lambda k, col: f"=Hist!{col}{HR[k]}"
qrow("rev", "營收", [hq("rev", "G"), hq("rev", "H"), hq("rev", "I"), "=q4_rev"], note="FY2026E 前三季 1,282.7 十億元（筆記）＋ 4Q26 財測中點")
qrow("memp", "記憶體占營收", ["=mem_q1", "=mem_q2", "=mem_q3", "=mem_q4"], f="=F7/F5", tag="Interested-party", src="In 頁 C 節（2Q26、3Q26 為公司法說轉述；1Q26、4Q26 為假設）", fmt="0.0%")
qrow("mem", "記憶體產品線營收", [f"={c}5*{c}6" for c in "BCDE"], tag="Derived", src="營收 × 記憶體占比")
qrow("nm", "非記憶體產品線營收", [f"={c}5-{c}7" for c in "BCDE"], tag="Derived", src="營收 − 記憶體")
qrow("gp", "毛利", [hq("gp", "G"), hq("gp", "H"), hq("gp", "I"), "=E5*q4_gm"])
qrow("gm", "毛利率", [f"={c}9/{c}5" for c in "BCDE"], f="=F9/F5", tag="Derived", src="毛利 ÷ 營收", fmt="0.00%")
qrow("oi", "營業利益", [hq("oi", "G"), hq("oi", "H"), hq("oi", "I"), "=E5*q4_opm"])
qrow("opm", "營業利益率", [f"={c}11/{c}5" for c in "BCDE"], f="=F11/F5", tag="Derived", src="營業利益 ÷ 營收", fmt="0.00%")
qrow("ni", "歸屬母公司淨利", [hq("ni", "G"), hq("ni", "H"), hq("ni", "I"), "=q4_ni"], note="前三季累計 24.559（筆記）＝本列 B:D 加總")
qrow("eps", "EPS（元）", [hq("eps", "G"), hq("eps", "H"), hq("eps", "I"), "=E13/sh_q"], fmt="0.00", note="前三季累計 14.42（公司）；4Q26 財測 EPS 5.13–5.81")
qrow("pt", "稅前利益（＝歸屬淨利 ÷ nir）", [f"={c}13/nir" for c in "BCDE"], tag="Derived", src="稅前實績未取得：以 In 頁 nir 反推")
qrow("fcff4", "4Q26 stub 期 FCFF＝營業利益 ×（1 − 稅）＋（折舊 − 資本支出）× 營收 − 營運資金比例 × 4 ×（4Q 營收 − 3Q 營收）", [None, None, None, "=E11*(1-tax_w)+E5*(fc_da-fc_cx)-fc_wc*4*(E5-D5)"], f=None, tag="Derived", src="Q 頁 4Q26 模型；DCF 頁 stub 期用", note="營運資金以年化營收 × fc_wc 計；4Q 營收低於 3Q 時釋出現金")
QR["chk"] = Q.max_row + 1
Q.cell(QR["chk"], 1, "檢查：產品線合計 − 營收（應為 0）")
for c in "BCDEF": Q[f"{c}{QR['chk']}"] = f"={c}7+{c}8-{c}5"; Q[f"{c}{QR['chk']}"].number_format = "0.000000"
Q.cell(QR["chk"] + 1, 1, "檢查：前三季營收 − 筆記前三季累計 1,282.7（捨入，應為 0）"); Q[f"B{QR['chk'] + 1}"] = "=SUM(B5:D5)-1282.7"; Q[f"B{QR['chk'] + 1}"].number_format = "0.000"
assert QR["rev"] == 5 and QR["memp"] == 6 and QR["mem"] == 7 and QR["nm"] == 8 and QR["gp"] == 9 and QR["oi"] == 11 and QR["ni"] == 13, QR
Q.column_dimensions["A"].width = 70
for c, w in zip("BCDEFGHIJ", [11, 11, 11, 14, 11, 14, 50, 8, 50]): Q.column_dimensions[c].width = w

# =============================================================== PL
PLW = wb.create_sheet("PL")
PLW["A1"] = ("PL — 三情境損益（IFRS 財報口徑，GAAP；本模型無 Non-GAAP 指標）。金額：十億新台幣；EPS：新台幣。FY2025A 為實績；FY2026E＝前三季實績＋4Q26 財測中點（Q 頁）；"
             "FY2027E 起為情境推導（記憶體與非記憶體兩條產品線的營收年增 × 營業利益率；FY2029 起為長期值）。")
PLW["A2"] = "表頭 FY…A＝實績、FY…E＝模型。三情境在 FY2025A、FY2026E 相同。稅前利益與所得稅實績未取得，以 In 頁 nir 反推（Derived）。"
PB = {}
def pl_block(r0, s):
    R = {}; r = r0
    PLW.cell(r, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
    for cc in range(1, 3 + len(YEARS)): PLW.cell(r, cc).fill = SUB
    r += 1; R["hdr"] = r
    for j, h in enumerate(["項目", "單位"] + [f"FY{y}{'A' if y <= 2025 else 'E'}" for y in YEARS], 1):
        c = PLW.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1
    def row(key, lab, unit):
        nonlocal r
        PLW.cell(r, 1, lab); PLW.cell(r, 2, unit); R[key] = r; r += 1
        return r - 1
    def put(rr, y, f, fmt):
        c = PLW[f"{YC[y]}{rr}"]; c.value = f; c.number_format = fmt
    dg = {"A": "+dg_up", "B": "", "C": "-dg_dn"}[s]; dm = {"A": "+dm_up", "B": "", "C": "-dm_dn"}[s]
    NF, PF, XF = "#,##0.000", "0.0%", "0.000"
    rme = row("mem", "記憶體產品線營收", "NT$B"); rnm = row("nm", "非記憶體產品線營收（核心元件、類比、分立、被動等）", "NT$B")
    rr = row("rev", "營收", "NT$B"); ryo = row("yoy", "營收年增率（YoY）", "%")
    rcg = row("cogs", "營業成本（COGS）", "NT$B"); rgp = row("gp", "毛利", "NT$B"); rgm = row("gmr", "毛利率", "%")
    rox = row("opx", "營業費用（＝毛利 − 營業利益）", "NT$B"); rop = row("ebit", "營業利益", "NT$B"); rom = row("ebitm", "營業利益率", "%")
    rfi = row("fin", "其他收入（業外淨額，主要為融資成本）", "NT$B"); rpt = row("pti", "稅前利益（FY2025A、FY2026E 以 nir 反推）", "NT$B")
    rtx = row("tax", "所得稅與非控制權益（＝稅前 − 歸屬淨利）", "NT$B"); rni = row("ni", "稅後淨利（歸屬母公司）", "NT$B"); rnm_ = row("nim", "淨利率", "%")
    rsh = row("sh", "股數（十億股；＝淨利 ÷ EPS）", "十億股"); rep = row("eps", "EPS（元）", "NT$"); rny = row("niy", "淨利年增率（YoY）", "%")
    PLW.cell(r, 1, "產品線比重與營運資金").font = BOLD; r += 1
    rmp = row("memp", "記憶體占營收", "%"); rmg = row("memg", "記憶體產品線營收年增", "%"); rng = row("nmg", "非記憶體產品線營收年增", "%")
    rwc = row("nwc", "淨營運資金（＝營收 × 營運資金比例；期末，示意）", "NT$B"); rdw = row("dnwc", "營運資金增加（＝營運資金比例 × 營收增量；DCF 同式）", "NT$B")
    rck = row("chk", "檢查：產品線合計 − 合併營收（應為 0）", "NT$B")
    for y in YEARS:
        c = YC[y]; p = YC.get(y - 1)
        if y == 2025:
            put(rr, y, f"=Hist!F{HR['rev']}", NF); put(rme, y, f"=mem_25*{c}{rr}", NF); put(rnm, y, f"={c}{rr}-{c}{rme}", NF)
            put(rgp, y, f"=Hist!F{HR['gp']}", NF); put(rop, y, f"=Hist!F{HR['oi']}", NF); put(rni, y, f"=Hist!F{HR['ni']}", NF)
            put(rpt, y, f"={c}{rni}/nir", NF); put(rep, y, f"=Hist!F{HR['eps']}", "0.00")
        elif y == 2026:
            put(rme, y, f"=Q!F{QR['mem']}", NF); put(rnm, y, f"=Q!F{QR['nm']}", NF); put(rr, y, f"=Q!F{QR['rev']}", NF)
            put(rgp, y, f"=Q!F{QR['gp']}", NF); put(rop, y, f"=Q!F{QR['oi']}", NF); put(rni, y, f"=Q!F{QR['ni']}", NF)
            put(rpt, y, f"=Q!F{QR['pt']}", NF); put(rep, y, f"=Q!F{QR['eps']}", "0.00")
        else:
            gm_ = {2027: "g_mem_27", 2028: "g_mem_28"}.get(y, "g_mem_lr"); gn_ = {2027: "g_nm_27", 2028: "g_nm_28"}.get(y, "g_nm_lr")
            d_ = dg if y <= 2028 else ""
            put(rme, y, f"={p}{rme}*(1+{gm_}{d_})", NF); put(rnm, y, f"={p}{rnm}*(1+{gn_}{d_})", NF)
            put(rr, y, f"={c}{rme}+{c}{rnm}", NF)
            om = {2027: "opm_27", 2028: "(opm_27+opm_lr)/2"}.get(y, "opm_lr")
            put(rop, y, f"={c}{rr}*({om}{dm})", NF); put(rgp, y, f"=gm_f*{c}{rr}", NF)
            put(rfi, y, f"=nop_pct*{c}{rr}", NF); put(rpt, y, f"={c}{rop}+{c}{rfi}", NF); put(rni, y, f"={c}{rpt}*nir", NF)
            put(rsh, y, f"={p}{rsh}*(1+sh_g)" if y > 2027 else "=sh_q*(1+sh_g)", XF); put(rep, y, f"={c}{rni}/{c}{rsh}", "0.00")
        if y <= 2026:
            put(rfi, y, f"={c}{rpt}-{c}{rop}", NF); put(rsh, y, f"={c}{rni}/{c}{rep}", XF)
        put(rcg, y, f"={c}{rr}-{c}{rgp}", NF); put(rox, y, f"={c}{rgp}-{c}{rop}", NF); put(rtx, y, f"={c}{rpt}-{c}{rni}", NF)
        put(rgm, y, f"={c}{rgp}/{c}{rr}", PF); put(rom, y, f"={c}{rop}/{c}{rr}", PF); put(rnm_, y, f"={c}{rni}/{c}{rr}", PF)
        put(rmp, y, f"={c}{rme}/{c}{rr}", PF); put(rwc, y, f"=fc_wc*{c}{rr}", NF)
        put(rck, y, f"={c}{rme}+{c}{rnm}-{c}{rr}", "0.000000")
        if y >= 2026:
            put(ryo, y, f"={c}{rr}/{p}{rr}-1", PF); put(rny, y, f"={c}{rni}/{p}{rni}-1", PF)
            put(rmg, y, f"={c}{rme}/{p}{rme}-1", PF); put(rng, y, f"={c}{rnm}/{p}{rnm}-1", PF); put(rdw, y, f"=fc_wc*({c}{rr}-{p}{rr})", NF)
    R["end"] = r
    return R
r0 = 4
for s in SC:
    PB[s] = pl_block(r0, s); r0 = PB[s]["end"] + 2
PLW.column_dimensions["A"].width = 62; PLW.column_dimensions["B"].width = 8
for y in YEARS: PLW.column_dimensions[YC[y]].width = 11
PLW.freeze_panes = "C4"

# =============================================================== DCF
DW = wb.create_sheet("DCF")
DW["A1"] = ("DCF — 標準版：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例）；FY2027–FY2032 明確期。"
            "金額：十億新台幣。4Q26（2026-10-01 到 2026-12-31）用 Q 頁 stub 期 FCFF，加入淨現金。")
DW["A2"] = ("EBIT＝PL 頁營業利益；稅率＝tax_w。通路商的營運資金占營收約兩成，營收成長吸走現金、營收下滑釋出現金；營運資金的融資（短期借款）列在淨負債，"
            "所以 WACC 的負債權重約七成。融資成本在 WACC 內，不在 FCFF 內；PL 頁的業外淨額（主要為融資成本）不進 NOPAT。")
paths = [dict(name=s, label=f"情境 {s}（{SCN[s]}）", rev={y: f"PL!{YC[y]}{PB[s]['rev']}" for y in FY_X}, rev0=f"PL!{YC[2026]}{PB[s]['rev']}",
              ebit={y: f"PL!{YC[y]}{PB[s]['ebit']}" for y in FY_X}, tax={y: "tax_w" for y in FY_X}, stub_fcff=f"Q!$E${QR['fcff4']}") for s in SC]
DW.cell(4, 1, "（營收推導見 PL 頁；淨現金橋見下方檢查列與 In 頁 F、M2 節）").font = Font(italic=True)
R = FD.write_detail(DW, 5, paths, FY_X, 1.0, fmt="#,##0.000", stub=True, title="三情境 FCFF 明細（十億新台幣；期中慣例）")
nc_bs = f"Hist!$B${HR['cash']}+inv_k*Hist!$B${HR['lti']}-(Hist!$B${HR['stb']}+Hist!$B${HR['cltd']}+Hist!$B${HR['ltb']}+Hist!$B${HR['bond']}+Hist!$B${HR['stn']})-(Hist!$B${HR['lsc']}+Hist!$B${HR['lsn']})-Hist!$B${HR['nci']}-pref_v"
R["end"] = FD.write_checks(DW, R["end"], nc_bs=nc_bs, nc_note="資產負債表（Hist 頁，2026-09-30）：現金＋長期投資 − 借款（含應付短期票券）− 租賃 − 非控制權益 − 特別股請求額") + 1
DW.column_dimensions["A"].width = 62; DW.column_dimensions["B"].width = 34
for c in "CDEFGH": DW.column_dimensions[c].width = 12

# =============================================================== Val
V = wb.create_sheet("Val")
V["A1"] = "Val — 估值（新台幣）。目標價＝DCF 與 Comparable 加權；評等依上檔空間固定規則（五級）。"
V["A2"] = ("目標時點為評價日（2026-12-31）後 12 個月；DCF 情境價值以股權成本推到 12 個月後。Comparable＝同業前瞻 P/E 法與同業 P/B 法加權（In 頁 w_pb）；"
           "同業前瞻 EPS 與每股淨值由 stockanalysis 頁面的價格 ÷ 倍數反推（報價日不同），屬資料商（Interested-party）。")
T = {}; t0 = 4
V.cell(t0, 1, "0. 目標價、現價與投資建議（新台幣）").font = BOLD
hdr(V, t0 + 1, ["項目", "A（樂觀）", "B（基準）", "C（保守）", "說明"])
S = FD.write_summary(wb, V, 30, R, list(SC), ["tp_wA", "tp_wB", "tp_wC"], fmt="#,##0.00", title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；明細見 DCF 頁）",
                     beta_note="摩根士丹利 β 1.34 去槓桿、Blume 調整後，依本公司 D／E 重新加槓桿")
V.cell(S["g"], 1, "永續成長率 g＝MIN(上限 3%, rf)"); V.cell(S["ronic"], 1, "永續期 RONIC＝WACC 加成（基準加成 0）")
V.cell(S["wacc"], 5, "(E × ke ＋ D × kd ×（1 − t）) ÷ (E ＋ D)；另有 Sens 用的 WACC 調整項（基準 0）")
V.cell(S["v12"], 1, "DCF 情境價值推到 12 個月後（×（1＋ke）^目標時點年數 − 期間股利）")
q = S["dcf"] + 2
V.cell(q, 1, "0.2 Comparable（電子通路同業；前瞻 P/E 與 P/B；倍數＝2026-11-20 收盤 ÷ 資料商頁面反推的前瞻 EPS 或每股淨值）").font = BOLD
hdr(V, q + 1, ["同業", "代號", "前瞻 P/E", "P/B", "日期", "來源", "標記", "來源誘因"])
SA_INC = "資料商（stockanalysis）彙整賣方共識 EPS 與財報；賣方研究有交易業務誘因"
PEERS = [("文曄", "3036.TW", 213.50, 7.72, 2.18, "2026-10-06", "https://stockanalysis.com/quote/tpe/3036/statistics/"),
         ("至上", "8112.TW", 74.70, None, 1.23, "2026-11-23", "https://stockanalysis.com/quote/tpe/8112/statistics/"),
         ("Arrow Electronics", "ARW", 209.76, 9.49, 1.53, "2026-10-23", "https://stockanalysis.com/stocks/arw/statistics/"),
         ("Avnet", "AVT", 88.64, 7.77, 1.45, "2026-10-22", "https://stockanalysis.com/stocks/avt/statistics/")]
PEER_ROWS = []
for i, (nm, tk, sp, fpe, pb, dt, url) in enumerate(PEERS, q + 2):
    c11 = close(tk)
    V.cell(i, 1, nm); V.cell(i, 2, tk)
    if fpe: c = V.cell(i, 3, f"={c11}/({sp}/{fpe})"); c.font = BLUE; c.number_format = "0.00"
    else: V.cell(i, 3, "—")
    c = V.cell(i, 4, f"={c11}/({sp}/{pb})"); c.font = BLUE; c.number_format = "0.00"
    V.cell(i, 5, PX_DATE)
    V.cell(i, 6, f"{url}（{dt} 頁面：價格 {sp}、Forward PE {fpe if fpe else 'n/a'}、P/B {pb}）；前瞻 EPS＝{sp} ÷ {fpe if fpe else '—'}、每股淨值＝{sp} ÷ {pb}；× 2026-11-20 收盤 {c11}（closes_extra_20261207_new2.csv）")
    V.cell(i, 7, "Interested-party"); V.cell(i, 8, SA_INC); PEER_ROWS.append(i)
p1, pl_ = PEER_ROWS[0], PEER_ROWS[-1]
V.cell(pl_ + 1, 1, "未列入中位數：至上 8112.TW 無前瞻 P/E（頁面近 12 月 P/E 3.83，2026-11-23）；只列入 P/B 中位數")
q2 = pl_ + 2
def tset(rr, key, label, fs, fmt, note=""):
    V.cell(rr, 1, label); T[key] = rr
    for c, f in zip("BCD", fs):
        if f is None: continue
        V[f"{c}{rr}"] = f; V[f"{c}{rr}"].number_format = fmt
    if note: V[f"E{rr}"] = note
tset(q2, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C{p1}:C{pl_})", None, None], "0.00", "文曄、Arrow、Avnet（至上無前瞻 P/E）")
tset(q2 + 1, "pmed_a", "同業前瞻 P/E 中位數（含 pe_adj、乘相對倍數調整係數）", [f"=(B{q2}+pe_adj)*rel_k", None, None], "0.00", "基準 pe_adj＝0、rel_k＝1.00（未調整：缺前瞻倍數歷史）")
tset(q2 + 2, "feps", "12 個月後的前瞻 EPS（情境加權；＝FY2028 EPS）", ["=" + "+".join(f"tp_w{s}*PL!{YC[2028]}{PB[s]['eps']}" for s in SC), None, None], "0.00",
     "目標時點 2027-12-31 的下一會計年度＝FY2028；避免以 FY2026 記憶體高點 EPS 作基準（判斷題 2）")
tset(q2 + 3, "comp_pe", "Comparable：P/E 法", [f"=B{q2 + 1}*B{q2 + 2}", None, None], "#,##0.00", "同業中位數 × 上列 EPS")
tset(q2 + 4, "pbmed", "同業 P/B 中位數（乘相對倍數調整係數）", [f"=MEDIAN(D{p1}:D{pl_})*rel_k", None, None], "0.00", "四家同業")
tset(q2 + 5, "bvps", "目標時點每股淨值（情境加權）", ["=(Hist!$B$" + str(HR["eq"]) + "+q4_ni+" + "+".join(f"tp_w{s}*PL!{YC[2027]}{PB[s]['ni']}" for s in SC) + "-pref_v)/sh_v-dps_tgt", None, None], "0.00",
     "＝(2026-09-30 歸屬母公司權益＋4Q26 淨利＋FY2027 淨利（情境加權）− 特別股請求額）÷ 評價用股數 − 期間股利；特別股口徑與 DCF 一致")
tset(q2 + 6, "comp_pb", "Comparable：P/B 法", [f"=B{q2 + 4}*B{q2 + 5}", None, None], "#,##0.00", "同業 P/B 中位數 × 目標時點每股淨值")
tset(q2 + 7, "comp_ntd", "Comparable 目標價（P/E 與 P/B 加權）", [f"=(1-w_pb)*B{q2 + 3}+w_pb*B{q2 + 6}", None, None], "#,##0.00", "w_pb 見 In 頁 B 節")
r = t0 + 2
tset(r, "px", f"現價（{PX_DATE} 收盤；3702.TW）", ["=px", None, None], "#,##0.00", "投資地圖資料夾的收盤價 CSV（新增兩家收盤檔）"); r += 1
tset(r, "dcf_s", "DCF 情境價值推到 12 個月後", [f"={c}{S['v12']}" for c in "BCD"], "#,##0.00", "本頁 0.1 節"); r += 1
tset(r, "dcf", "DCF 目標價（情境加權）", [f"=B{S['dcf']}", None, None], "#,##0.00", "情境權重見 In 頁"); r += 1
tset(r, "comp", "Comparable 目標價（市場主流同業法）", [f"=B{q2 + 7}", None, None], "#,##0.00", "同業前瞻 P/E 法與 P/B 法加權（0.2 節）；相對倍數調整係數 1.00（未調整）"); r += 1
tset(r, "tpw", "目標價（DCF 與 Comparable 加權）", [f"=tp_w_dcf*B{T['dcf']}+(1-tp_w_dcf)*B{T['comp']}", None, None], "#,##0.00", "DCF 權重 × DCF 目標價＋（1 − DCF 權重）× Comparable 目標價"); r += 1
defname("tp_w_ntd", f"Val!$B${T['tpw']}")
tset(r, "cons", "市場共識目標價（本模型只取得單一券商：摩根士丹利 2026-11-23）", ["=cons_tp", None, None], "#,##0.00", "摩根士丹利 79（中立）；共識平均未取得（Interested-party）"); r += 1
tset(r, "up", "上檔空間：加權目標價", [f"=B{T['tpw']}/B{T['px']}-1", None, None], "0.0%", "現價＝In 頁現價（2026-11-20 收盤）"); r += 1
tset(r, "upc", "上檔空間：Comparable 目標價", [f"=B{T['comp']}/B{T['px']}-1", None, None], "0.0%"); r += 1
tset(r, "tier", "上檔空間級距（六級，供分組）", [f'=IF(B{T["up"]}>0.5,"大於 50%",IF(B{T["up"]}>0.25,"25%–50%",IF(B{T["up"]}>=0,"0%–25%",IF(B{T["up"]}>=-0.25,"0%～−25%",IF(B{T["up"]}>=-0.5,"−25%～−50%","小於 −50%")))))', None, None], "@", "規格：六級分組"); r += 1
tset(r, "rec", "投資建議", [f'=IF(B{T["up"]}>0.5,"強力買進",IF(B{T["up"]}>0.25,"買進",IF(B{T["up"]}>=-0.25,"中立",IF(B{T["up"]}>=-0.5,"放空","強力放空"))))', None, None], "@",
     "固定規則：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空（規格 3a 前第 3 節）"); r += 1
tset(r, "band", "價格帶（DCF 保守～樂觀）", [f'=TEXT(D{T["dcf_s"]},"#,##0")&"～"&TEXT(B{T["dcf_s"]},"#,##0")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）"); r += 1
tset(r, "div", "DCF ÷ Comparable（背離倍數）", [f"=B{T['dcf']}/B{T['comp']}", None, None], "0.00", "大於 1.5 或小於 0.67 時在 README 揭露（本模型的揭露門檻；權重不改）"); r += 1
tset(r, "up1204", "參考：以 2026-12-04 收盤計的上檔空間（不進評等）", [f"=B{T['tpw']}/{PX_1204}-1", None, None], "0.0%", f"2026-12-04 收盤 {PX_1204}（closes_extra_20261207_new2.csv）"); r += 1
assert r < 30, r
m0 = q2 + 10
V.cell(m0, 1, "3. 現價隱含倍數").font = BOLD
hdr(V, m0 + 1, ["項目", "A", "B", "C", "說明"])
for i, y in enumerate((2026, 2027, 2028)):
    tset(m0 + 2 + i, f"pe{y}", f"現價 ÷ FY{y} EPS（模型）", [f"=px/PL!{YC[y]}{PB[s]['eps']}" for s in SC], "0.0", "FY2026 三情境相同（前三季實績＋財測）" if y == 2026 else "")
tset(m0 + 5, "pe27c", "現價 ÷ FY2027 EPS（摩根士丹利 2026-08-18）", ["=px/cons_eps27", None, None], "0.0", "賣方預估早於 3Q26 財報")
tset(m0 + 6, "pb0", "現價 ÷ 2026-09-30 每股淨值", [f"=px/(Hist!$B${HR['eq']}/sh_v)", None, None], "0.00", "歸屬母公司權益 ÷ 評價用股數")
V.column_dimensions["A"].width = 62
for c in "BCD": V.column_dimensions[c].width = 15
V.column_dimensions["E"].width = 80; V.column_dimensions["F"].width = 60

# =============================================================== Sens
SE = wb.create_sheet("Sens")
SE["A1"] = ("Sens — 目標價敏感度：加權目標價（新台幣；Val 第 0 節）一次動一個輸入。上段＝DCF 參數與權重（閉式公式，與 DCF 頁明細同式）；"
            "下段＝經營輸入的整本重算快照（wpg/sens_wpg.py 以環境變數覆寫 In 頁後重建、LibreOffice 重算，結果寫入 wpg/sens.json）。")
SE["A2"] = "讀法：相對基準＝該案例加權目標價 ÷ 基準加權目標價 − 1；「—」＝該案例只有單邊。Comparable 在 DCF 參數案例不變（DCF 權重案例除外）。"
SJ = os.path.join(HERE, "sens.json")
SNAP = json.load(open(SJ, encoding="utf-8")) if (os.path.exists(SJ) and not os.environ.get("WPG_SNAP") and not OVR) else None
CASES_W = [(("資本支出 ÷ 營收 ±0.1pt", "每年資本支出比例 −0.1pt／＋0.1pt（通路商輕資產）") + c[2:]) if c[4] == "fc_cx_d" else c for c in FD.SENS_CASES]
first, last, nxt = FD.write_sens(SE, 6, R, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comp']}", base_ref=f"Val!$B${T['tpw']}", fmt="#,##0.00",
                                 title="目標價參數敏感度（標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）", beta_du="beta_du", usd=True, cases=CASES_W)
SE.cell(nxt, 1, "同業前瞻 P/E 中位數 ±1 倍"); SE.cell(nxt, 2, "Comparable P/E 法＝(中位數 ± 1) × 前瞻 EPS；DCF、P/B 法不變"); SE.cell(nxt, 8, "pe_adj")
for col, side in ((3, "lo"), (5, "hi")):
    SE.cell(nxt, col, f"=tp_w_dcf*Val!$B${T['dcf']}+(1-tp_w_dcf)*((1-w_pb)*(Val!$B${q2}+pe_adj_{side})*rel_k*Val!$B${q2 + 2}+w_pb*Val!$B${q2 + 6})").number_format = "#,##0.00"
    SE.cell(nxt, col + 1, f"={get_column_letter(col)}{nxt}/G{nxt}-1").number_format = "+0.0%;-0.0%;0.0%"
SE.cell(nxt, 7, f"=Val!$B${T['tpw']}").number_format = "#,##0.00"
b0 = nxt + 3
SE.cell(b0 - 1, 1, "經營輸入的整本重算快照（一次動一組輸入；低／高＝In 頁敏感度低／高欄）").font = BOLD
hdr(SE, b0, ["參數", "設定（低／高）", "低：加權目標價", "低：相對基準", "高：加權目標價", "高：相對基準", "基準加權目標價", "鍵"])
rb = b0 + 1; SJ_ROWS = []
if SNAP:
    for cs in SNAP["cases"]:
        k = cs["key"]; lo = SNAP["biz"].get(k, {}).get("低"); hi = SNAP["biz"].get(k, {}).get("高")
        SE.cell(rb, 1, cs["label"]); SE.cell(rb, 2, cs["setting"]); SE.cell(rb, 8, cs["keys"])
        for col, v in ((3, lo), (5, hi)):
            if v is None: SE.cell(rb, col, "—"); SE.cell(rb, col + 1, "—")
            else:
                SE.cell(rb, col, v["tp"]).number_format = "#,##0.00"
                SE.cell(rb, col + 1, f"={get_column_letter(col)}{rb}/G{rb}-1").number_format = "+0.0%;-0.0%;0.0%"
        SE.cell(rb, 7, f"=Val!$B${T['tpw']}").number_format = "#,##0.00"
        SJ_ROWS.append(rb); rb += 1
SE.cell(rb, 1, "註：快照案例為常數（wpg/sens.json），不隨本頁公式重算；改 In 頁後須重跑 wpg/sens_wpg.py 並重建（否則頁底模型狀態＝STALE）。")
SE.column_dimensions["A"].width = 50; SE.column_dimensions["B"].width = 56; SE.column_dimensions["H"].width = 28
for c in "CDEFG": SE.column_dimensions[c].width = 15
SJ_MAP = {cs["key"]: rr for cs, rr in zip(SNAP["cases"], SJ_ROWS)} if SNAP else {}
SE_USD = next((rr for rr in range(first, last + 1) if SE.cell(rr, 1).value == "美元口徑折現"), None)

# =============================================================== RevDCF（比照 abb/）
RV = wb.create_sheet("RevDCF")
D = R["paths"]["B"]; col = R["col"]
RV["A1"] = "RevDCF — 反向 DCF：現價隱含什麼。一次只動一個驅動、其餘維持基準（情境 B），反解到「現價」；全為公式，只讀 DCF、Val、PL、In 頁，不影響目標價。"
RV["A2"] = ("讀法：DCF 部分反解「情境 B 的 DCF 價值推到 12 個月後＝現價」；營業利益率為 FY2027–FY2032 統一加減的百分點；營收倍數為 FY2027 起各年同乘的倍數；"
            "WACC 用網格內插。反解值超出合理範圍時照實列出，不外推。")
hdr(RV, 4, ["項目", "值", "說明"])
rv = {}
def kv(key, lab, f, fmt, note=""):
    r_ = RV.max_row + 1; RV.cell(r_, 1, lab); RV.cell(r_, 2, f).number_format = fmt; RV.cell(r_, 3, note); rv[key] = r_
kv("px", "現價", "=px", "#,##0.00", "2026-11-20 收盤")
kv("v0", "支持現價所需的評價日每股價值", "=(px+dps_tgt)/(1+ke)^t_tgt", "#,##0.00", "＝（現價＋期間股利）÷（1＋股權成本）^目標時點")
kv("nc", "淨現金滾到評價日（NT$B；含 stub 期 FCFF；負值＝淨負債）", f"=Val!$C${S['ncr']}", "#,##0.000", "Val 0.1 節情境 B 欄")
kv("sh", "評價用稀釋股數（十億股）", "=sh_v", "0.000")
kv("evr", "支持現價所需的企業價值 EV（NT$B）", f"=B{rv['v0']}*B{rv['sh']}-B{rv['nc']}", "#,##0.000")
kv("ev", "模型企業價值 EV（情境 B；NT$B）", f"=DCF!$C${D['ev']}", "#,##0.000")
kv("evx", "EV 需放大為模型的倍數", f"=B{rv['evr']}/B{rv['ev']}", "0.00")
kv("vb", "模型：情境 B 評價日每股價值", f"=DCF!$C${D['val']}", "#,##0.00")
RV.cell(RV.max_row + 2, 1, "(a) 現價隱含的營業利益率（FY2027–FY2032 統一加減；其他不變）").font = BOLD
cl = lambda y: col[y]
sl = "+".join(f"DCF!{cl(y)}{D['rev']}*DCF!{cl(y)}$%d*DCF!{cl(y)}{D['df']}" % R["frac"] for y in FY_X)
last_c = cl(FY_X[-1])
kv("slope", "EV 對利益率 1 個百分點的敏感度（NT$B／pt）", f"=(1-tax_w)*(({sl})+DCF!{last_c}{D['rev']}*(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv)/(1+wacc)^{R['tvt']})/100", "#,##0.000", "FCFF 與終值的 NOPAT 隨利益率線性變動")
kv("dm", "現價隱含的利益率加減（百分點；負值＝現價低於模型）", f"=(B{rv['evr']}-B{rv['ev']})/B{rv['slope']}", "0.00", "＝(所需 EV − 模型 EV) ÷ 敏感度")
kv("m0", "模型：FY2027–FY2032 平均營業利益率（情境 B）", "=AVERAGE(" + ",".join(f"PL!{YC[y]}{PB['B']['ebitm']}" for y in FY_X) + ")", "0.00%")
kv("m1", "現價隱含的平均營業利益率", f"=B{rv['m0']}+B{rv['dm']}/100", "0.00%")
RV.cell(RV.max_row + 2, 1, "(b) 現價隱含的營收規模（FY2027 起各年同乘的倍數；利益率與資本支出比例不變）").font = BOLD
kv("w1", "FY2027 營運資金增量調整項（NT$B；乘 fc_wc × FY2026 營收 × 第一年現值因子）", f"=fc_wc*PL!{YC[2026]}{PB['B']['rev']}*DCF!{cl(FY_X[0])}{R['frac']}*DCF!{cl(FY_X[0])}{D['df']}", "#,##0.000")
kv("s", "現價隱含的營收倍數", f"=(B{rv['evr']}+B{rv['w1']})/(B{rv['ev']}+B{rv['w1']})", "0.00", "終值與各年 FCFF 隨營收同比放大")
kv("r27", "模型 FY2027 營收（NT$B）", f"=PL!{YC[2027]}{PB['B']['rev']}", "#,##0.0")
kv("r27i", "現價隱含的 FY2027 營收（NT$B）", f"=B{rv['r27']}*B{rv['s']}", "#,##0.0")
RV.cell(RV.max_row + 2, 1, "(c) 現價隱含的 WACC（網格內插；情境 B；RONIC 隨 WACC）").font = BOLD
gr = RV.max_row + 1
RV.cell(gr, 1, "WACC 網格"); RV.cell(gr + 1, 1, "情境 B 價值推到 12 個月後")
grid = [0.04 + 0.005 * i for i in range(17)]
for i, w in enumerate(grid):
    cc = get_column_letter(2 + i); RV[f"{cc}{gr}"] = w; RV[f"{cc}{gr}"].number_format = "0.0%"
    RV[f"{cc}{gr + 1}"] = "=" + FD.value_expr(R, "B", w=f"{cc}{gr}"); RV[f"{cc}{gr + 1}"].number_format = "#,##0.00"
c1 = get_column_letter(2 + len(grid) - 1)
kv("wm", "網格內索引（價值 ≥ 現價的最後一格）", f"=MATCH(B{rv['px']},B{gr + 1}:{c1}{gr + 1},-1)", "0", "價值隨 WACC 遞減")
kv("wi", "現價隱含的 WACC（線性內插）", f"=IFERROR(INDEX(B{gr}:{c1}{gr},B{rv['wm']})+(INDEX(B{gr + 1}:{c1}{gr + 1},B{rv['wm']})-B{rv['px']})/(INDEX(B{gr + 1}:{c1}{gr + 1},B{rv['wm']})-INDEX(B{gr + 1}:{c1}{gr + 1},B{rv['wm']}+1))*0.005,\"超出網格\")", "0.00%")
kv("w0", "模型 WACC", "=wacc", "0.00%")
RV.cell(RV.max_row + 2, 1, "(d) Comparable：現價隱含的倍數").font = BOLD
kv("cm", "現價隱含的前瞻 P/E（現價 ÷ 12 個月後前瞻 EPS）", f"=px/Val!$B${q2 + 2}", "0.0", "對照同業中位數")
kv("cp", "同業前瞻 P/E 中位數", f"=Val!$B${q2}", "0.0")
RV.column_dimensions["A"].width = 70; RV.column_dimensions["B"].width = 14; RV.column_dimensions["C"].width = 60

# =============================================================== Recon
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 對帳：公司實績（媒體與資料商轉述）、賣方預估與本模型；差異即列。單位：十億新台幣（除每股與比率）。"
hdr(RC, 3, ["項目", "對照值", "本模型或另一來源", "差異", "出處與口徑", "等級"])
def rec(lab, a, b, src, grade="Verified", fmt="#,##0.000", rel=False):
    r_ = RC.max_row + 1; RC.cell(r_, 1, lab)
    RC.cell(r_, 2, a).number_format = fmt; RC.cell(r_, 3, b).number_format = fmt
    RC.cell(r_, 4, f"=C{r_}-B{r_}" if not rel else f"=C{r_}/B{r_}-1").number_format = fmt if not rel else "0.0%"
    RC.cell(r_, 5, src); RC.cell(r_, 6, grade)
rec("FY2025 營收：筆記年度值 999.1 對四季加總", 999.1, f"=Hist!F{HR['rev']}", "四季加總 999.109；一致")
rec("FY2025 營業利益：筆記年度值 19.970 對四季加總", 19.970, f"=Hist!F{HR['oi']}", "一致")
rec("FY2025 EPS：Fugle 5.77 對四季 EPS 加總（本模型採用）", 5.77, f"=Hist!F{HR['eps']}", "口徑差：官方 114 年度基本 EPS 5.77 即普通股口徑（甲種特別股 2024-12-27 已收回）；資料商四季加總 5.40 與之差約 0.424 十億元，來源待以官方季報核對（見 Hist M 欄）", "Interested-party", "0.00")
rec("FY2025 稅後：筆記區間 9.7–10.1 對四季加總", 9.9, f"=Hist!F{HR['ni']}", "口徑不一（歸屬母公司 vs 含非控制權益）；本模型採四季歸屬淨利加總", "Interested-party")
rec("前三季 2026 歸屬淨利：筆記 24.559 對季度加總", 24.559, f"=SUM(Hist!G{HR['ni']}:I{HR['ni']})", "一致")
rec("前三季 2026 EPS：公司 14.42 對季度加總", 14.42, f"=SUM(Hist!G{HR['eps']}:I{HR['eps']})", "差 −0.35：季度 EPS 為各季流通股口徑，累計 EPS 為加權股數口徑（未查證）", "Verified", "0.00")
rec("FY2026 EPS：本模型對摩根士丹利（2026-08-18）", "=cons_eps26", f"=PL!{YC[2026]}{PB['B']['eps']}", "賣方預估早於 3Q26 財報", "Interested-party", "0.00")
rec("FY2026 EPS：本模型對未具名券商投顧（2026-11-19）", "=brk_eps26", f"=PL!{YC[2026]}{PB['B']['eps']}", "同為 3Q26 財報後", "Interested-party", "0.00")
rec("FY2027 EPS：本模型情境 B 對摩根士丹利（2026-08-18）", "=cons_eps27", f"=PL!{YC[2027]}{PB['B']['eps']}", "摩根士丹利 2026-11-23 另下修 2028 EPS 25%（新值未取得）", "Interested-party", "0.00")
rec("FY2027 EPS：本模型情境 B 對未具名券商投顧（2026-11-19）", "=brk_eps27", f"=PL!{YC[2027]}{PB['B']['eps']}", "投顧假設高基期延續；本模型假設記憶體正常化（判斷題 2）", "Interested-party", "0.00")
rec("FY2028 EPS：本模型情境 B 對摩根士丹利（2026-08-18）", "=cons_eps28", f"=PL!{YC[2028]}{PB['B']['eps']}", "同上", "Interested-party", "0.00")
rec("賣方目標價（摩根士丹利 79）對本模型加權目標價", "=cons_tp", f"=Val!$B${T['tpw']}", "單一券商；共識平均未取得", "Interested-party", "#,##0.00")
rec("4Q26 財測 EPS 中點 5.47 對本模型 4Q26 EPS", 5.47, f"=Q!E{QR['eps']}", "財測 EPS 5.13–5.81；本模型＝財測淨利中點 ÷ 1.743 十億股", "Interested-party", "0.00")
rec("AI 直接曝險（本模型假設，只作對照）對公司「運算相關（含伺服器）」占比", 0.52, "=ai_pct", "公司 3Q26：運算相關 52%（Interested-party）；本模型 AI 直接曝險 10–30%（Assumed），兩者口徑不同", "Assumed", "0.0%")
rec("淨營運資金 ÷ 營收：2026-09-30 年化對本模型假設", f"=Hist!B{HR['nwcr']}", "=fc_wc", "季末年化 0.16；FY2025 約 0.19、1Q26 約 0.18（筆記）", "Derived", "0.000")
RC.column_dimensions["A"].width = 66
for c, w in zip("BCDEF", [14, 18, 12, 110, 16]): RC.column_dimensions[c].width = w

METHOD = ["負債權重：市值權重下負債占約 67%，是循環高點的槓桿；本模型自己預測 2027–2028 年營運資金釋出約 570 億元、槓桿會下降。改用正常槓桿（負債 ÷ 市值約 1.2 倍）時，β 與股權成本同步降低，折現率幾乎不變，所以權重本身不是問題。",
          "真正的缺陷在 β：前版先做 Blume 調整、再用高點槓桿去槓桿，得無槓桿 β 0.47，折現率只有 5.4%。v0.2 改回全體個股的順序（先去槓桿、再 Blume 調整），約 0.67，折現率約 6.4%。",
          "幣別口徑混用：kd 以美元利率為主（美元借款約 2/3），ke 用新台幣 rf。",
          "同業 β 差距很大：台灣兩家（大聯大 0.05、文曄 0.25）遠低於美國兩家（Avnet 1.08、Arrow 1.17）。只看美國同業，無槓桿 β 約 0.9，評等會再降。",
          "這是方法題，不擋合併。"]
r_ = RC.max_row + 2
RC.cell(r_, 1, "方法判斷題（待決策者；不改基準、不擋合併）").font = BOLD
for t in METHOD:
    r_ += 1; RC.cell(r_, 1, t)
# =============================================================== Coord
CO = wb.create_sheet("Coord")
CO["A1"] = "Coord — 三層基準：本模型不讀上游三層基準（Tokenomics、Wattonomics、硬體層皆未讀）。電子通路商的營收是零組件轉手量，沒有對應的上游市場值；AI 曝險只作對照（In 頁 C 節）。"
CO["A2"] = ("狀態：另一側讀數不適用：本模型沒有讀取任何上游基準，三層協調 C4 兩讀數與另一側讀數快照不適用（未讀上游者於本頁標明）；本頁不含對帳中判定。"
            "記憶體產品線的營收年增為個股假設（In 頁 C 節）；若上游日後建立記憶體市場值（價格 × 位元出貨），可改讀並開對帳單。")
CO.cell(4, 1, "讀取項目"); CO.cell(4, 2, "版本"); CO.cell(4, 3, "用在哪裡")
for c in range(1, 4): CO.cell(4, c).font = BOLD; CO.cell(4, c).fill = HDR
CO.cell(5, 1, "（無）"); CO.cell(5, 2, "—"); CO.cell(5, 3, "本模型所有產業變數為個股假設（Assumed），見 In 頁 C、D 節")
CO.cell(6, 1, "會計年度對應（FY 減 CY）"); CO.cell(6, 2, 0)
CO.cell(8, 1, "建議補進上游（不改上游；README 同列）：記憶體通路量（記憶體市場值 × 通路占比）與 AI 伺服器料件的通路轉手量，可作為電子通路次產業的共同驅動。")
CO.column_dimensions["A"].width = 90; CO.column_dimensions["C"].width = 70

# =============================================================== Sources
SO = wb.create_sheet("Sources")
SO["A1"] = "Sources — 來源與等級（多數經媒體或資料商轉述，等級 2；公開資訊觀測站原文、公司財報頁未取得）"; SO["A1"].font = BOLD
hdr(SO, 3, ["來源", "內容", "等級", "日期", "網址或檔案"])
for i, row_ in enumerate([
    ("資料蒐集筆記（本 repo）", "3Q26 與歷史季度損益、4Q26 財測、產品別、資產負債表、月營收、賣方觀點與資料缺口", "Interested-party／Verified（轉述）", "2026-12-07", NOTE_F),
    ("chinatimes 2026-11-19", "3Q26 法說：記憶體 58%、運算相關 52%", "Interested-party（媒體轉述公司說法）", "2026-11-19", "chinatimes（筆記）"),
    ("富邦 e-Broker 合併資產負債表", "2026-09-30 現金、借款、租賃、營運資金、權益；4Q25–3Q26 應收與短期借款", "Verified（資料商轉載）", "2026-09-30", "fubon-ebrokerdj.fbs.com.tw（筆記）"),
    ("markets/invest_map/data 收盤價 CSV", "3702.TW 77.5（2026-11-20）、80.6（2026-12-04）；同業 3036.TW、8112.TW、ARW、AVT", "Verified", PX_DATE, "markets/invest_map/data/closes_extra_20261207_new2.csv"),
    ("stockanalysis 同業統計頁", "同業 Forward PE、P/B 與頁面價格（反推前瞻 EPS 與每股淨值）", "Interested-party（資料商）", "2026-10-06～2026-11-23", "stockanalysis.com（Val 頁 0.2 節逐列網址）"),
    ("摩根士丹利 2026-11-23、2026-08-18（媒體轉述）", "降評中立、目標價 160 → 79、β 1.34、EPS 預估", "Interested-party（賣方）", "2026-11-23", "筆記"),
    ("未具名券商投顧 2026-11-19（媒體轉述）", "EPS 2026 年 19.73、2027 年 20.94；股利 9、10 元", "Interested-party（賣方）", "2026-11-19", "筆記"),
    ("Damodaran Country Risk Premium；Trading Economics 台灣 10 年期公債；美國財政部 10 年期", "CRP 0.78%、rf 1.98%、美國 rf 5.00%（與光寶科模型同值）", "Verified", "2026-11-04", "liteon/build_liteon.py 同源"),
    ("未取得", "公開資訊觀測站原文、公司財報頁（SERVER_ERROR）、goodinfo、technews；3Q26 稅前／所得稅／利息費用、現金流量表；2025 年度現金股利（特別股收回已由 114 年度官方財報確認，v0.1.1）", "—", "2026-12-07", "未找到"),
], 4):
    for j, v in enumerate(row_, 1): SO.cell(i, j, v)
SO.column_dimensions["A"].width = 44; SO.column_dimensions["B"].width = 90; SO.column_dimensions["E"].width = 70

# =============================================================== README（最後建立，插到最前）
RD_ = wb.create_sheet("README", 0)
def lit(s):
    s = s.replace('"', '""')
    return "&".join('"' + s[i:i + 90] + '"' for i in range(0, len(s), 90)) if s else '""'
def F(*parts):
    out = []
    for p_ in parts:
        if isinstance(p_, str): out.append(lit(p_))
        else: out.append(f'TEXT({p_[0]},"{p_[1]}")' if len(p_) > 1 else p_[0])
    return "=" + "&".join(out)
vv = lambda k, c="B": f"Val!{c}{T[k]}"
bb = lambda key, y, s="B": f"PL!{YC[y]}{PB[s][key]}"
rr_ = [1]
def put(text, bold=False):
    RD_.cell(rr_[0], 1, text)
    if bold: RD_.cell(rr_[0], 1).font = BOLD
    RD_.cell(rr_[0], 1).alignment = Alignment(wrap_text=True, vertical="top")
    rr_[0] += 1
SNAPOK = bool(SJ_MAP)
put(f"大聯大控股（3702.TW）個股模型 {VER}　成品日 {BUILD_DATE}；股價基準日 {PX_DATE}（收盤）。AI 供應鏈 Project：提議新次產業「電子通路」（由主串整合時定）；首版。", True)
put("用途：以 Excel 為事實基礎，檢驗大聯大（亞洲最大電子零組件通路商）在記憶體缺貨與 AI 伺服器拉貨下的獲利能否持續，以及現價隱含什麼。金額：十億新台幣；股價與目標價：新台幣；會計年度＝日曆年。")
put("分部：產品線「記憶體」與「非記憶體」（核心元件、類比與混合訊號、分立、被動、光電等）；公司揭露記憶體占營收 2Q26 54%、3Q26 58%（歷史約 25%）[Interested-party：法說會轉述]。地區別：中國與香港 63%、東南亞 19%、北美 8%。")
put("三層基準：本模型不讀上游三層基準（通路商的營收是轉手量，沒有對應的上游市場值；見 Coord 頁）。所有產業變數為個股假設，列在 In 頁 C、D 節。")
put(F("估值：目標價＝DCF（標準版 FCFF、WACC ", ("wacc", "0.0%"), "、永續成長 ", ("g_tv", "0.0%"), "）與 Comparable（同業前瞻 P/E 中位數 ", (vv("pmed"), "0.0"), " 倍 × FY2028 EPS，與同業 P/B 中位數 ",
      (vv("pbmed"), "0.00"), " 倍 × 目標時點每股淨值，兩法各半）各半；DCF 情境價值以股權成本推到 12 個月後；評等依上檔空間固定規則（五級）。"))
put("展示層", True)
put(F("大聯大 FY2026 營收約 ", (bb("rev", 2026), "#,##0"), " 十億元、EPS ", (bb("eps", 2026), "0.00"), " 元，是記憶體缺貨推高的高基期；本模型假設 FY2027 起記憶體正常化，加權目標價 ",
      (vv("tpw"), "0.00"), " 元，較現價 ", (vv("px"), "0.00"), " 元 ", (vv("up"), "+0.0%;-0.0%"), "，評等", (vv("rec"),), "。"))
put(F("投資建議條件式：評等依上檔空間分五級（大於 +50% 強力買進、+25% 到 +50% 買進、−25% 到 +25% 中立、−50% 到 −25% 放空、小於 −50% 強力放空）；本模型上檔空間 ",
      (vv("up"), "+0.0%;-0.0%"), "；DCF 價值約為 Comparable 的 ", (vv("div"), "0.0"), " 倍，評等主要取決於兩法的權重（DCF 權重 0.3／0.7 時見 Sens）。"))
put(F("命題 1：營運資金與融資成本是現金流與估值的主導變數——記憶體缺貨同時推升營收、庫存與借款：應收帳款由 2025 年底 ", (f"Hist!B{HR['ar_q']}", "0"), " 十億元增至 2026-09-30 ",
      (f"Hist!E{HR['ar_q']}", "0"), " 十億元，短期借款由 ", (f"Hist!B{HR['stb_q']}", "0"), " 增至 ", (f"Hist!E{HR['stb_q']}", "0"), " 十億元；營收每增減 1 元，約有 ",
      ("fc_wc", "0.00"), " 元營運資金跟著吸走或釋出。"))
put(F("命題 2：FY2026 的高基期（EPS ", (bb("eps", 2026), "0.00"), " 元）能否持續——本模型基準假設記憶體產品線 FY2027 年減 ", ("-g_mem_27", "0%"), "、FY2028 年減 ", ("-g_mem_28", "0%"),
      "，營業利益率由 FY2026 的 ", (bb("ebitm", 2026), "0.00%"), " 回到長期 ", ("opm_lr", "0.00%"), "；情境 B 的 FY2028 EPS ", (bb("eps", 2028), "0.00"), " 元。價格反轉時會出現庫存跌價與信用風險（情境 C）。"))
put(F("命題 3：通路商的 AI 曝險是轉手量，不是附加價值——公司揭露運算相關（含伺服器）占 52%，但 AI 直接曝險本模型只假設約 ", ("ai_pct", "0%"), "（區間 ", ("ai_pct_lo", "0%"), "–", ("ai_pct_hi", "0%"),
      "，只作對照）；毛利率約 ", (bb("gmr", 2026), "0.0%"), "，AI 拉貨提高的是營收與營運資金，不是單位利潤。"))
put(F("重點 1：DCF 目標價 ", (vv("dcf"), "0.00"), " 元、Comparable ", (vv("comp"), "0.00"), " 元，加權 ", (vv("tpw"), "0.00"), " 元；DCF 高主要因為負債占資本約 ", ("1-w_e", "0%"),
      "、稅後債務成本 ", ("kd_at", "0.0%"), "，WACC 只有 ", ("wacc", "0.0%"), "；同業前瞻 P/E 只有 ", (vv("pmed"), "0.0"), " 倍，市場以低倍數反映高槓桿與循環。"))
put(F("重點 2：FY2027E 營收 ", (bb("rev", 2027), "#,##0"), " 十億元（", (bb("yoy", 2027), "+0.0%;-0.0%"), "）、EPS ", (bb("eps", 2027), "0.00"), " 元；摩根士丹利 2026-08 預估 ", ("cons_eps27", "0.00"),
      " 元、未具名投顧 2026-11 預估 ", ("brk_eps27", "0.00"), " 元，本模型介於兩者之間。"))
put(F("重點 3：營收下滑時營運資金釋出現金——情境 B 的 FY2027 營運資金減少約 ", (f"-{bb('dnwc', 2027)}", "0"), " 十億元，使 FY2027 FCFF 高於 NOPAT；情境 C 釋出更多，但 EBIT 也較低。"))
put(F("重點 4：三情境 DCF 價值（推到 12 個月後）A／B／C 為 ", (vv("dcf_s", "B"), "0"), "／", (vv("dcf_s", "C"), "0"), "／", (vv("dcf_s", "D"), "0"), " 元；WACC ±1pt 使加權目標價變動約 ",
      (f"Sens!D{first}", "+0%;-0%"), "／", (f"Sens!F{first}", "+0%;-0%"), "，是最敏感的參數之一。"))
put(F("重點 5：以 2026-12-04 收盤 ", (str(PX_1204), "0.0"), " 元計，上檔空間 ", (vv("up1204"), "+0.0%;-0.0%"), "（參考，不進評等）；賣方目標價（摩根士丹利 2026-11-23）", ("cons_tp", "0"), " 元。"))
put("命題回覆", True)
put(F("回覆 1：營運資金比例 ", ("fc_wc", "0.00"), " 下，情境 B FY2026–FY2032 營收由 ", (bb("rev", 2026), "#,##0"), " 變為 ", (bb("rev", 2032), "#,##0"),
      " 十億元；營運資金比例取低／高（", ("fc_wc_lo", "0.00"), "／", ("fc_wc_hi", "0.00"), "）時加權目標價變動見 Sens。融資成本以業外淨額占營收 ", ("nop_pct", "0.00%"), " 計（EPS），在 DCF 中由 WACC 的債務成本承擔。"))
put(F("回覆 2：現價隱含 FY2027–FY2032 平均營業利益率 ", (f"RevDCF!B{rv['m1']}", "0.00%"), "（模型基準 ", (f"RevDCF!B{rv['m0']}", "0.00%"), "）；現價 ÷ FY2028 EPS（情境 B）",
      (vv("pe2028", "C"), "0.0"), " 倍，同業前瞻 P/E 中位數 ", (vv("pmed"), "0.0"), " 倍。"))
put(F("回覆 3：AI 直接曝險只作對照（", ("ai_pct", "0%"), "），不進模型；記憶體占營收 FY2026 ", (bb("memp", 2026), "0%"), "（FY2025 約 ", ("mem_25", "0%"), "），記憶體循環才是承重變數。"))
put("", False)
put("版本要點（v0.2，2026-12-24；v0.1.1，2026-12-20）", True)   # 兩版併在同一列：README 列數不可變（每週換價錨點在下方固定列）
put("• v0.2：長期營業利益率 2.1% → 1.8%、毛利率 4.2% → 3.8%：改用公司自己 2021–2025 年 20 季實績平均（營業利益率 1.78%）；前版 2.1% 高於這五年任何一年的年均，沒有依據。4Q26 仍取公司財測中點：10、11 月月營收加季末月慣例推得全季約 5,120–5,220 億元，落在財測 4,800–5,300 億元內。無槓桿 β 0.47 → 約 0.68：換算順序改為全體共用規則（先去槓桿、再 Blume 調整），折現率 5.4% → 6.4%。其他輸入不變。　• v0.1.1：依官方 115Q3 合併財報更正（Gemini G-A01R2 第 11 批 A02-wpg-01、02、04）：(1) 債務補列應付短期票券面額 9.980 十億元（原只列銀行借款）；(2) 特別股已於 2024-12-27 全數收回，特別股請求額 3.0 → 0；(3) 第四次可轉債已於 2026-11-05 掛牌、應付公司債歸零原因、FY2025 EPS 口徑說明更正；相對倍數係數補區間；README 現價說明改隨換價更新。其他輸入不變。")
put("版本要點（v0.1.0）", True)
for t in ["首版：工作單 docs/workorders/20261207_新增兩家_大聯大_高力.md；資料見 " + NOTE_F + "（第一個建置代理）。骨架比照 abb/（新建模型版面）、台股欄位比照 liteon/。",
          "FY2026E＝前三季實績（3Q26 於 2026-11-17 公布）＋ 4Q26 財測中點；FY2027–FY2032 三情境 A 樂觀／B 基準／C 保守，權重 0.3／0.5／0.2；終值以 g＝MIN(3%, 台灣 10 年期公債殖利率)、RONIC＝WACC。",
          "Coord／alt 讀數：不適用（本模型未讀上游三層基準；見 Coord 頁）。"]:
    put("• " + t)
put("待判斷（區間與標記；判斷由決策者或未參與者複核）", True)
for t in ["1. 特別股：甲種特別股已於 2024-12-27 全數收回，115Q3 財報未見乙種，v0.1.1 起不扣（pref_v＝0）[Verified]。（以下為 v0.1.0 原判斷，保留備查）原預設未贖回，以 3.0 十億元自股東權益價值扣除 [Assumed]，區間 0–3.0。反證：富邦 4Q25 起特別股股本為 0，且 2026 年各季 EPS＝歸屬淨利 ÷ 約 1,745 百萬股（未見特別股股利扣除）[Derived]；若已贖回，每股價值約 +1.7 元。",
          "2. 估值基準 EPS：不用 FY2026 記憶體高點（EPS 約 19–20 元），FY2027E 正常化到約 12–14 元（筆記預設）；Comparable 用 FY2028 EPS（情境加權）；記憶體產品線 FY2027 −30%、FY2028 −15%，營業利益率 FY2027 2.3% [Assumed]、長期 1.8%（公司 2021–2025 年 20 季實績平均 1.78%）[Derived]。",
          "3. 淨營運資金占營收 0.19（區間 0.16–0.21）[Derived]：FY2025 約 0.19、1Q26 約 0.18、2026-09-30 年化 0.16。",
          "4. 同業前瞻 EPS：以 stockanalysis 頁面價格 ÷ Forward PE 反推（文曄、Arrow、Avnet；報價日 10-06～10-23，資料偏舊）；至上無前瞻 P/E，只進 P/B 中位數 [Interested-party]。Comparable 兩法各半（w_pb 0.5）[Assumed]。",
          "5. 相對倍數調整係數 1.00（未調整：缺五檔前瞻倍數歷史；原則 18 承重項）[Assumed]。",
          "6. WACC：債務 295.2 十億元（含應付短期票券 9.98；v0.1.1）、市值約 135 十億元，負債權重約七成；kd 4.4%（區間 3.3–5.5%）[Assumed]；稅率 20%（17–25%）[Assumed]。β：摩根士丹利 1.34，先去槓桿再 Blume 調整（v0.2 更正順序，β_u 0.47 → 約 0.67；同業去槓桿後中位數 Blume 為 0.67–0.86）；第二來源 Yahoo Finance／stockanalysis「Beta (5Y Monthly)」0.05（同一資料供應鏈），近零 β 對高槓桿通路商不可信，基準不納入；兩來源平均時加權目標價見 Sens「β 取兩來源」案例。1.34 是否已是調整後 β 無法查證（媒體轉述未說明）。負債權重用 2026-09-30 的高點還是正常水準，對折現率影響很小（槓桿降低時 β 同步降低），見 README.md。DCF 與 Comparable 背離大；依工作單照規格揭露，不改權重。",
          "7. 12 個月內股利：FY2025 普通股現金股利每股 3.80 元（chinatimes 2026-05-12；媒體轉述，來源等級 2）[Interested-party]，依規格 3a 採最近一次已發放年度股利。",
          "8. 業外淨額（主要為融資成本）占營收 −0.30%（區間 −0.45%～−0.15%）；3Q26 稅前、所得稅與利息費用未取得，淨利 ÷ 稅前 0.78 [Assumed]。",
          '="9. 評等以 2026-11-20 收盤 "&TEXT(px,"0.0")&" 計（每週換價更新）。"']:
    put(t)
put("資料缺口（不臆造；查到後改值）", True)
for t in ["特別股：已查證全數收回（v0.1.1）；2022–2025 年度損益細項（稅前、所得稅、非控制權益、股數）；3Q26 稅前、所得稅、營業外、利息費用與現金流量表。",
          "2026 年庫藏股；第四次可轉債（2026-11-05 掛牌，上限 15 十億元）轉換價格；應付公司債 1Q26 5.31 → 3Q26 0：第二、三次可轉債 2026-07-24、交換公司債 2026-08-08 收回（115Q3 附註六（十八））。",
          "β：自算產業 β 沒有通路商群組；查過 Yahoo Finance 3702.TW 頁、stockanalysis 3702 統計頁（皆 0.05，同一資料供應鏈）與一次網路搜尋，未找到第三個獨立來源；1.34 是否已調整未查證。同業前瞻 EPS 只有資料商頁面反推值，報價日早於 11-20。",
          "AI 直接曝險：公司只揭露「運算相關 52%」「運算／伺服器 45%」，不是 AI 直接曝險；本模型 10–30% [Assumed] 只作對照。",
          "FY2025 EPS：本模型 Hist 採資料商四季加總 5.40；官方 114 年度基本 EPS 5.77（普通股口徑，甲種特別股 2024-12-27 已收回），差額來源待以官方季報核對（v0.1.1）；融資成本占營收的兩個口徑（0.25% 與 0.8–1%）互相矛盾；9 月單月營收未取得。",
          "WebFetch 失敗：公司財報頁（SERVER_ERROR）、goodinfo、technews、公開資訊觀測站原文；本版外部查詢只用於同業倍數（stockanalysis 四頁）與兩次搜尋（未得答案）。"]:
    put("• " + t)
put("方法判斷題（待決策者；不改基準、不擋合併）", True)
for t in METHOD:
    put("• " + t)
put("建議補進上游（本模型不讀上游，不改上游）", True)
for t in ["新次產業「電子通路」：大聯大為樣板，同業文曄、至上、Arrow、Avnet；建議地圖分層由主串決定。",
          "上游記憶體市場值（價格 × 位元出貨）與通路占比：可作為記憶體產品線營收的上游驅動，取代本模型的年增假設。",
          "自算產業 β 新增「電子通路」群組（3702、3036、8112、ARW、AVT）。",
          "tools/data 前瞻倍數歷史補 3702、3036、8112、ARW、AVT，以便做相對倍數調整。"]:
    put("• " + t)
put("已知限制", True)
for t in ["多數數字為媒體或資料商轉述（來源等級 2），未讀到公開資訊觀測站原文。",
          "稅前利益與所得稅為反推；折舊攤銷與資本支出為假設（輕資產，對估值影響小）。",
          "DCF 把營運資金借款列為債務、以低 kd 折現，WACC 偏低；市場以低本益比定價，兩法背離大（Val 頁「DCF ÷ Comparable」）。",
          "目標時點為評價日後 12 個月；匯率不預測（財報幣別即新台幣）。"]:
    put("• " + t)
RD_.column_dimensions["A"].width = 160

# =============================================================== 治理（stamp_governance）與每週換價掛鉤
sys.path.insert(0, os.path.join(ROOT, "tools", "model_governance"))
import stamp_governance as SG  # noqa: E402
import os as _o; sys.path.insert(0, _o.path.join(ROOT, "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "wpg")  # 每週換價（tools/weekly_px/README.md）；須在治理戳記之前，輸入指紋才含換價後的 In 頁現價（2026-12-07，否則換價後 Sens 模型狀態為 STALE）
print(SG.apply(wb, HERE, "wpg", VER, snapshot_tp=(SNAP["_base"]["tp"] if SNAP else None)))
if os.environ.get("WPG_ROWMAP"):
    json.dump({"T": T, "S": S, "q2": q2, "m0": m0, "PB": PB, "QR": QR, "HR": HR, "rv": rv, "first": first, "last": last, "nxt": nxt, "SJ_MAP": SJ_MAP, "SE_USD": SE_USD},
              open(os.environ["WPG_ROWMAP"], "w"), ensure_ascii=False, indent=1)
wb.save(sys.argv[1])
