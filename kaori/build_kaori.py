# 高力熱處理（8996.TW）個股模型 v0.1.1（2026-12-16；v0.1.0＝2026-12-07 新建；AI 供應鏈：電源與散熱，機櫃外液冷＋現場發電燃料電池熱組件）
# 用法：python3 kaori/build_kaori.py raw.xlsx ；再以 LibreOffice headless 重算（LO_PROFILE=/tmp/lo_kaori）
# 會計年度＝日曆年，FY(t)＝CY(t)。金額：十億新台幣（NT$B）；EPS：新台幣；股數：十億股。口徑：IFRS 合併，歸屬母公司淨利（非控制權益 < 1%，以合併稅後淨利近似）。
# 產業變數：液冷（基準以機櫃外 CDU／浸沒槽／熱交換計）讀 Wattonomics v0.5.0 的 WIF_Spend_fac_cool；燃料電池（Bloom Energy SOFC Hot Box）讀 Wattonomics v0.5.0 的 WIF_Spend_self_gen（自建發電）。
# 分層：高力液冷產品線同時有機櫃內（In-Rack CDU、機架分歧管）與機櫃外（In-Row CDU、浸沒、後門熱交換器），營收拆分未揭露；基準讀 Wattonomics 機櫃外設施冷卻（機櫃內占比 lc_in 基準 0，區間 0–30%，機櫃內部分讀 Siliconomics AI 液冷市場成長）。板式熱交換器與其他無上游基準，為個股 [Assumed]。
# 環境變數：KAORI_OVERRIDE="鍵=@lo;鍵=@hi;鍵=數值"（敏感度整本重算用）；KAORI_ROWMAP=路徑（輸出列位置供 gen_html_json.py）；KAORI_SENS_RUN=1（略過業務主因表）。
import sys, os, json, glob, csv, hashlib
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(ROOT, "tools"))
sys.path.insert(0, os.path.join(ROOT, "siliconomics"))
import fcff_dcf as FD
import reader as SIL   # Siliconomics 快照（唯讀；只讀 AI 液冷市場成長）
import relative_multiple as RMX

VER, BUILT = "0.2", "2026-12-24"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7"); KEY = PatternFill("solid", fgColor="FFF2CC")
wb = openpyxl.Workbook()
def hdr(ws, row, labels):
    for j, h in enumerate(labels, 1):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)
SC = ("A", "B", "C")
OVR = {}
for part in filter(None, os.environ.get("KAORI_OVERRIDE", "").split(";")):
    k, v = part.split("=", 1); OVR[k] = v

# ---------------- 外部資料（唯讀）：Wattonomics 快照 v0.5.0；價格檔 ----------------
WF = os.path.join(ROOT, "wattonomics", "data", "wattonomics_snapshot_v0.5.0.json")
WS = json.load(open(WF, encoding="utf-8"))
WN = WS["names"]; WSHA = WS["source"]["sha256"]
assert WS["source"]["version"] == "v0.5.0", WS["source"]
assert open(os.path.join(ROOT, "wattonomics", "data", "CURRENT_SNAPSHOT"), encoding="utf-8").read().strip() == "wattonomics_snapshot_v0.5.0.json"
LIQ = SIL.NAMES["SIF_LiqMkt_Base"]   # AI 液冷市場（機櫃內；US$B）2026–2029
assert len(LIQ) == 4 and SIL.NAMES["SIF_LiqPen_Base"][0] == 0.55, LIQ
SILV = SIL.VERSION
# 情境重算（tools/coord/scen_run.py；2026-12-18）：SIL_SCEN_RATIO＝"r27,r28,r29" 時，產業量（液冷市場、Wattonomics 冷卻／自建發電／設施支出）
# 自 2027 起 × 比值（三情境同乘；本模型沒有情境 A 供給側讀數）。只供情境目標價，正式建置不受影響。
if SIL.SCEN_RATIO:
    _sr = dict(zip((2027, 2028, 2029), (float(x) for x in SIL.SCEN_RATIO.split(","))))
    LIQ = [v * _sr.get(2026 + i, 1) for i, v in enumerate(LIQ)]
    WN = dict(WN)
    for _y, _m in _sr.items():
        for _k in ("WIF_Spend_fac_cool", "WIF_Spend_self_gen", "WIF_Spend_fac_sum"):
            WN[f"{_k}_{_y}"] *= _m
PXFILES = ("markets/invest_map/data/closes_extra_20261207_new2.csv", "markets/prices/anchor_20261120.csv", "markets/invest_map/data/closes_20261109_20261120.csv")
def px_of(tk, day="2026-11-20"):
    out = None
    for f in PXFILES:
        for r in csv.reader(open(os.path.join(ROOT, f), encoding="utf-8")):
            if r and r[0] == tk and r[2] == day: out = float(r[3]); break
        if out: break
    assert out, (tk, day)
    return out
PX = px_of("8996.TW"); PX1204 = px_of("8996.TW", "2026-12-04")
assert PX == 923.0 and PX1204 == 1305.0, (PX, PX1204)
PXP = {tk: px_of(tk) for tk in ("3324.TWO", "3017.TW", "3653.TW", "6805.TW", "2308.TW", "VRT", "BE", "ALFA.ST")}
CLOSES = "工作單 20261207_新增兩家；Yahoo Finance 日線收盤 2026-11-20（markets/invest_map/data/closes_extra_20261207_new2.csv；幣別欄空白，視為新台幣）。12-04 收盤 1,305（兩週 +41%）只作 README 註記，不進估值"
WATT = f"Wattonomics 快照 v0.5.0（wattonomics/data/wattonomics_snapshot_v0.5.0.json，sha256 {WSHA[:12]}…）"
INC_SELL = "賣方與資料商報價；與公司或承銷無直接關係，但賣方有評等與覆蓋誘因"
INC_MGMT = "公司管理層說法或指引：有行銷與維持股價的誘因，且說法偏正面"
INC_MEDIA = "財經媒體與部落格轉述公司說法或券商報告：二手來源，有流量誘因，原文未全文讀取"

# ---------------- 公司原文與轉載來源（G0-7a：讀到原文全文才標 1；搜尋逐字摘錄或轉載標 2） ----------------
MOPS_BS = "公開資訊觀測站 t187ap07_L_ci 上市公司資產負債表 115 年第 3 季（TWSE OpenAPI https://openapi.twse.com.tw/v1/opendata/t187ap07_L_ci，出表日 1151205；來源等級 1：官方資料表）"
MDJ_BS = "MoneyDJ 資產負債表季表（合併，百萬元；2026.3Q 欄；網址見 Sources 頁，2026-12-07 讀取；來源等級 2：轉載財報科目）"
WG_IS = "玩股網損益表季表（合併，千元；2023Q1–2026Q3；https://www.wantgoo.com/stock/8996/financial-statements/income-statement ，2026-12-07 讀取；來源等級 2：轉載財報科目）"
YTM = "Yahoo 奇摩股市月營收（千元；2026/01–2026/10；https://tw.stock.yahoo.com/quote/8996/revenue ，頁面讀取 2026-11-09；來源等級 2）"
MW1113 = "理財周刊 2026-11-13（https://www.moneyweekly.com.tw/_Article?AID=262060 ；3Q26 與前三季損益摘要；來源等級 2）"
FG1202 = "富果直送：高力 2026-12-02 法說會備忘錄（https://blog.fugle.tw/post/earnings-call-8996-2026-12-02 ；AI 整理摘要，非公司簡報原文；來源等級 2）"
FG0310 = "富果直送：高力 2026-03-10 法說會備忘錄（https://blog.fugle.tw/post/earnings-call-8996-2026-03-10 ；AI 整理摘要；來源等級 2）"
MDJ1002 = "MoneyDJ 2026-10-02（https://www.moneydj.com/kmdj/news/newsviewer.aspx?a=ea8dd226-f98d-4d68-8f68-980069af5815 ；來源等級 2）"
UAN_CB = "uanalyze 高力 CB 40 億元（https://uanalyze.com.tw/articles/4722755687 ；來源等級 2）"
CTEE0917 = "工商時報 2026-09-17（https://www.ctee.com.tw/news/20260917701070-430205 ；來源等級 2）"
MDJWIKI = "MoneyDJ 理財網高力百科（https://www.moneydj.com/kmdj/wiki/wikiviewer.aspx?keyid=d0b2048a-f12b-48d9-81b0-13e16bdcd9ba ；2025 年產品別比重；來源等級 2）"
SA_FC = "stockanalysis.com 高力預測頁（https://stockanalysis.com/quote/tpe/8996/forecast/ ；頁面日期 2026-10-02；7 位分析師；來源等級 2：資料商）"
SA_ST = "stockanalysis.com 高力統計頁（https://stockanalysis.com/quote/tpe/8996/statistics/ ；頁面日期 2026-11-09）"
SA_IS = "stockanalysis.com 高力損益表（https://stockanalysis.com/quote/tpe/8996/financials/ ；頁面日期 2026-11-11；資料商轉載）"
SA_CF = "stockanalysis.com 高力現金流量表（https://stockanalysis.com/quote/tpe/8996/financials/cash-flow-statement/ ；頁面日期 2026-09-08；資料商轉載）"
CT0226 = "時報資訊（經 wantrich）2026-02-26（https://wantrich.chinatimes.com/news/20260226900718-420101 ；董事會決議 114 年度現金股利每股 4.6 元、除息日 2026-03-27；來源等級 2）"

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億新台幣（NT$B）；比例：%。每個輸入附來源（找不到者寫「未找到」）。"
IN["A2"] = ("標記：Verified／Interested-party／Analogy／Assumed／Derived（每列單一標記）；Interested-party 列另寫「來源誘因」。公司原文＝公開資訊觀測站（財報科目、月營收）；"
            "本次公司簡報與年報原文未能全文取得，法說內容取自媒體與 AI 整理摘要（來源等級 2），標 Interested-party。SemiAnalysis 未使用。")
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明", "來源誘因"])
rows = []
sec = lambda t: rows.append(("sec", t))
def inp(key, item, unit, lo, base, hi, tag, s1, s2="—", inc=None):
    if key in OVR:
        v = OVR[key]
        base = {"@lo": lo, "@hi": hi}.get(v, None) if v in ("@lo", "@hi") else float(v)
        assert base is not None, (key, v)
    rows.append((key, item, unit, lo, base, hi, tag, s1, s2, inc))

sec("A. 上游市場（讀 Wattonomics v0.5.0；單位 US$B；機櫃外設施冷卻、自建發電）")
for y in (2025, 2026, 2027, 2028, 2029):
    inp(f"mk_cool_{y % 100}", f"機房設施支出：冷卻（CDU、冰水機、CRAH 等；機櫃外）{y}", "US$B", None, WN[f"WIF_Spend_fac_cool_{y}"], None, "Derived",
        f"{WATT}：names.WIF_Spend_fac_cool_{y}", "邊界：機櫃內（冷板、機櫃內歧管）屬 IT 端、不計入；機櫃外冷卻屬設施端。高力液冷（CDU、浸沒槽、熱交換）歸此市場" if y == 2025 else "同上")
for y in (2025, 2026, 2027, 2028, 2029):
    inp(f"mk_self_{y % 100}", f"自建發電（表後發電：燃氣機組、往復機、燃料電池等）設備支出 {y}", "US$B", None, WN[f"WIF_Spend_self_gen_{y}"], None, "Derived",
        f"{WATT}：names.WIF_Spend_self_gen_{y}", "Wattonomics 的自建發電＝每 IT GW 自建量 × 單價 × 自建比例；不分技術別，燃料電池只是其中一部分。高力燃料電池營收以此市場的份額表達（Derived 校準）" if y == 2025 else "同上")
for y in (2026, 2027, 2028, 2029):
    inp(f"mk_liq_{y % 100}", f"AI 液冷市場（機櫃內；Siliconomics {SILV}，只用成長指數）{y}", "US$B", None, LIQ[y - 2026], None, "Derived",
        f"Siliconomics 快照 {SILV}（siliconomics/data/CURRENT_SNAPSHOT）：names.SIF_LiqMkt_Base[{y - 2026}]", "只用於機櫃內占比 lc_in 的成長指數（÷ 2026）；基準 lc_in＝0 時不進任何輸出。Siliconomics 市占表的殘差已含高力（雙重計算風險），份額不寫回上游" if y == 2026 else "同上")
sec("B. 情境（個股自訂；情境 A 樂觀、B 基準、C 保守；以上游市場 2028–2029 的倍數表達）")
for s, a28, a29 in (("A", 1.10, 1.15), ("B", 1.00, 1.00), ("C", 0.80, 0.65)):
    inp(f"um28_{s}", f"情境 {s}（個股自訂）：2028 設施冷卻市場 × 倍數", "x", None, a28, None, "Assumed", "個股自訂；B＝Wattonomics 基準原值，A／C 為上下緣（建議由 Wattonomics 提供官方上下情境；同 Vertiv 模型）", "2027 三情境同為 1.0")
    inp(f"um29_{s}", f"情境 {s}（個股自訂）：2029 設施冷卻市場 × 倍數", "x", None, a29, None, "Assumed", "同上", "—")
for s, a28, a29 in (("A", 1.10, 1.15), ("B", 1.00, 1.00), ("C", 0.75, 0.55)):
    inp(f"uf28_{s}", f"情境 {s}（個股自訂）：2028 自建發電市場 × 倍數", "x", None, a28, None, "Assumed", "個股自訂；自建發電取決於電網併網延遲與燃料電池相對燃氣機組的選擇，下緣取較寬（Assumed）", "2027 三情境同為 1.0")
    inp(f"uf29_{s}", f"情境 {s}（個股自訂）：2029 自建發電市場 × 倍數", "x", None, a29, None, "Assumed", "同上", "—")
inp("mk_adj", "設施冷卻市場 2028–2029 倍數（Sens 用；三情境同乘）", "x", 0.85, 1.0, 1.15, "Assumed", "Sens 用 ±15%", "—")
inp("mf_adj", "自建發電市場 2028–2029 倍數（Sens 用；三情境同乘）", "x", 0.75, 1.0, 1.25, "Assumed", "Sens 用 ±25%（自建發電較不確定）", "—")
sec("C. 營收結構：板式熱交換器、液冷、燃料電池（公司揭露的是「板式熱交換器」與「熱能產品」兩組；熱能產品內液冷與燃料電池的拆分為 Assumed）")
inp("phe_25", "2025 年板式熱交換器 ÷ 營收", "%", 0.24, 0.26, 0.28, "Interested-party", MDJWIKI + "：2025 年熱能產品約 74%、板式熱交換器約 26%", "2025-09 單月：板式熱交換器約 1.5 億元（年增 15.8%）、熱能產品約 4.8 億元（年增 93.1%；uanalyze 2026-10）", INC_MEDIA)
inp("lcs_25", "2025 年液冷 ÷ 熱能產品（其餘為燃料電池）", "x", 0.38, 0.45, 0.55, "Assumed", "公司 2025-09 說法：全年液冷約 30% 營收（uanalyze）；1Q25 約 18%；理財周刊 2025-12：10 月液冷約占一半。依 30%–40% 營收 ÷ 熱能產品 74% 推得 0.4–0.54", "公司未揭露液冷與燃料電池的金額或占比：未找到。僅影響 FY2025 歷史拆分的顯示，不進預測")
inp("phe_26", "2026 年板式熱交換器 ÷ 營收（FY2026 錨點）", "%", 0.13, 0.15, 0.18, "Assumed",
    "鏈：FY2025 板式熱交換器 26% × 6.581＝1.71 十億元，1–8 月年增 18.7%（工商時報 2026-09）→ FY2026 約 2.0；1H26 占 17.3%（" + FG0310.split("（")[0] + "之後的媒體轉述，經 富果 2026-08 個股分析）；3Q 法說：前三季「略低於 20%」（" + FG1202.split("（")[0] + "，AI 摘要）", "區間：下緣 13%（4Q 熱能產品放量擠壓）、上緣 18%（前三季略低於 20% 的讀法）；公司未揭露金額")
inp("lcs_26", "2026 年液冷 ÷ 熱能產品（其餘為燃料電池；FY2026 錨點）", "x", 0.45, 0.52, 0.60, "Assumed", "3Q 法說：前三季液冷與燃料電池合計近 80%，液冷略大於燃料電池（" + FG1202.split("（")[0] + "，AI 摘要）→ 液冷占熱能產品略高於 0.5", "公司未揭露兩者金額：未找到。0.52＝「略大於」的讀法；Sens 0.45／0.60")
inp("lc_in", "液冷營收中機櫃內占比（In-Rack CDU、機架分歧管；FY2026 液冷營收的拆分）", "%", 0.0, 0.0, 0.30, "Assumed",
    "公司產品線同時有機櫃內與機櫃外：工商時報 2024-06：In-Rack 250kW 機櫃式 CDU 與 CDM；Computex 2025：D2C In-Rack CDU、MGX 機架分歧管；機櫃外：In-Row CDU、浸沒、後門熱交換器（均來源等級 2：媒體轉述展示內容）",
    "機櫃內與機櫃外的營收拆分公司未揭露：未找到（兩來源均無拆分）。基準 0（沿用機櫃外讀 Wattonomics），區間 0–30%（Assumed）；機櫃內部分改讀 Siliconomics AI 液冷市場成長（比照雙鴻、奇鋐）；Siliconomics 市占表的殘差已含高力，故份額不寫回上游。Sens 案例 10%／20%／30%")
for y, lo, b, hi in ((27, 1.00, 1.35, 1.50), (28, 1.00, 1.40, 1.65), (29, 1.00, 1.40, 1.70)):
    inp(f"rel_lc_{y}", f"高力液冷份額 20{y} ÷ 2026（相對值）", "x", lo, b, hi, "Assumed",
        "前版 1.25：合併營收 2027 年只比 4Q26 年化高約 8%，等於新廠幾乎沒有貢獻；本版調到高約 19%。新廠空間約為現有兩倍、公司未給產能數字、4Q26 底前進駐（3Q 法說，AI 摘要；Interested-party）；2Q26 因客戶平台換代出貨放緩、3Q 隨新平台與新客戶回升（MoneyDJ 2026-10-02）" if y == 27 else "同上；產能與客戶集中度仍是上限",
        "公司特有：A 取高值（新客戶、CDU 單價提升）、B 基準、C 低值（同業 Vertiv、台達電、酷碼追趕）；份額數字：未找到" if y == 27 else "—", INC_MGMT)
for y, lo, b, hi in ((27, 0.95, 1.10, 1.50), (28, 1.00, 1.20, 1.60), (29, 1.00, 1.25, 1.70)):
    inp(f"rel_fc_{y}", f"高力燃料電池份額 20{y} ÷ 2026（相對值；對自建發電市場）", "x", lo, b, hi, "Assumed",
        "維持前版 1.10：產能目標是 2027 年底為 2025 年的三倍（優分析，https://uanalyze.com.tw/articles/6956163101），本值已使 2027 年營收為 2025 年的 3.2 倍，再調高就超過公司說的產能；現有產能 2H26 滿載、新產能依客戶訂單轉營收（3Q 法說，AI 摘要）；橋科廠 2027 下半年投產、高雄橋科總投資 32.5 億元（MoneyDJ 2026-10-02；uanalyze）；Bloom 產能由約 1 GW 增至 2 GW（2026 年底）、長期約 5 GW／年（Bloom 指引，Interested-party）" if y == 27 else "同上；2028 橋科廠全年貢獻",
        "公司特有：Bloom 出貨與高力供應比重（公司稱高力 Hot Box 供應比重上升至 50% 以上，富果 2026-08 轉述）；Bloom 營收指引（FY2026 4.4–4.6 十億美元）只作對帳" if y == 27 else "—", INC_MGMT)
for y, lo, b, hi in ((27, -0.02, 0.08, 0.15), (28, -0.02, 0.08, 0.15), (29, -0.03, 0.06, 0.12)):
    inp(f"g_phe_{y}", f"板式熱交換器（含加熱器與其他）營收年增 20{y}", "%", lo, b, hi, "Assumed",
        "1–8 月年增 18.7%（工商時報 2026-09）；熱泵庫存去化復甦（MoneyDJ 2025-08）；供應美國雲端業者的板式熱交換器預計 2H26 起出貨（經濟日報 2026-11 轉述法人，Interested-party）" if y == 27 else "同上",
        "無上游基準（Siliconomics、Wattonomics 均無板式熱交換器變數）：建議補進；加熱器：公司未單列，歸此列（未找到）" if y == 27 else "—")
sec("D. 損益")
inp("gm_x", "毛利率相對 FY2026 錨點的變動（FY2027 起，各情境共用）", "pt", -0.025, 0.0, 0.015, "Assumed", "3Q26 28.28%、前三季 27.99%、FY2025 27.3%（公司）；管理層目標維持約 28%（3Q 法說，AI 摘要）；新廠折舊與匯兌是下行因素", "FY2025 毛利率受新台幣升值壓抑（公司說明）")
for s, v in (("A", 0.005), ("B", 0.0), ("C", -0.02)):
    inp(f"gms_{s}", f"情境 {s}：毛利率額外加減（個股自訂）", "pt", None, v, None, "Assumed", "情境定義：下行情境含新廠稼動不足與價格壓力", "—")
inp("phi", "營業費用成長對營收成長的彈性", "x", 0.55, 0.65, 0.85, "Derived", "FY2026 錨點實測（Q 頁）：營業費用率 3Q26 10.5%、前三季 10.3%、FY2025 11.0%（公司損益；毛利減營業利益）", "規模效應：營業費用率由 FY2024 的 12% 降到 10%（3Q 法說：約 10%，對 2025 同期約 12%）")
inp("opx_adj", "營業費用額外占營收比（Sens 用；基準 0）", "pt", -0.02, 0.0, 0.02, "Assumed", "Sens 用 ±2 個百分點", "—")
inp("nop_f", "業外淨額（利息與其他；每年）", "NT$B", -0.15, 0.0, 0.10, "Assumed", "前三季業外淨額 +0.05（稅前 1.720 − 營業利益 1.672；玩股網）；CB 40 億元票面利率未取得（未找到）、利息費用於借款增加後上升", "—")
inp("nir_f", "稅後淨利 ÷ 稅前（FY2027 起）", "%", 0.75, 0.78, 0.80, "Derived", "前三季 1.337 ÷ 1.720＝0.777；3Q26 0.794；FY2025 0.789（玩股網）", "含有效稅率約 20%–23% 與非控制權益 < 1%")
inp("tax_f", "NOPAT 用稅率（＝1 − 稅後淨利 ÷ 稅前）", "%", None, "=1-nir_f", None, "Derived", "＝1 − nir_f；台灣營所稅 20%", "—")
inp("sh_g", "股數年變動（未計 CB 轉換）", "%", 0.0, 0.0, 0.01, "Assumed", "股本 9.248 億（2025 底）→ 9.363 億（2026-09-30；公開資訊觀測站）：CB 高力四轉換、員工認股等；庫藏股 50 萬股", "CB 五、六轉換另列 cb_conv（Sens）")
sec("E. FY2026 錨點（1Q–3Q 財報實績＋4Q 假設；實績逐季見 Q 頁）")
inp("q4g", "4Q26 營收季增（對 3Q26 營收 37.43 億元）", "%", 0.30, 0.349, 0.38, "Derived", "公司月營收：10 月 15.16 億（鉅亨，https://news.cnyes.com/news/id/6648772）、11 月 17.66 億（https://news.cnyes.com/news/id/6683408）；12 月假設與 11 月相同，全季 50.48 億 ÷ 37.43 億 − 1", "前版 +25%（公司法說「季增」的假設）；低＝12 月 15.8 億、高＝12 月 18.8 億", INC_MGMT)
inp("q_gm", "4Q26 毛利率", "%", 0.26, 0.28, 0.30, "Interested-party", FG1202 + "：毛利率目標維持約 28%", "3Q26 28.28%、2Q26 26.0%、1Q26 29.0%（玩股網）", INC_MGMT)
inp("q_opx", "4Q26 營業費用 ÷ 營收", "%", 0.09, 0.10, 0.115, "Assumed", "3Q26：(1,058.6 − 664.3) ÷ 3,742.7＝10.5%；前三季 10.3%（玩股網）", "3Q 法說：營業費用率約 10%（AI 摘要）")
inp("q_nop", "4Q26 業外淨額", "NT$B", -0.05, 0.0, 0.05, "Assumed", "1Q26 +0.051、2Q26 −0.006、3Q26 +0.003（玩股網：稅前 − 營業利益）", "CB 利息與借款增加為下行因素")
inp("q_nir", "4Q26 稅後淨利 ÷ 稅前", "%", 0.75, 0.78, 0.80, "Derived", "前三季 0.777（玩股網）", "—")
inp("ytd_ni", "1–3Q26 稅後淨利（財報累計）", "NT$B", None, 1.336621, None, "Verified", WG_IS + "：605,668＋200,836＋530,117 千元；時報：1Q26 歸母淨利 6.05 億元", MW1113 + "：前三季稅後淨利約 13.37 億元")
inp("ytd_eps", "1–3Q26 基本 EPS（公司揭露）", "NT$", None, 14.39, None, "Verified", MW1113 + "：前三季 EPS 14.39 元（1Q 6.54、3Q 5.70）", "富果 2026-12-02 法說備忘錄：約 14.4 元")
inp("sh_9m", "1–3Q26 加權股數（十億股）", "十億股", None, "=ytd_ni/ytd_eps", None, "Derived", "1–3Q 稅後淨利 ÷ 基本 EPS", "—")
inp("q_sh", "4Q26 與評價用股數（十億股；2026-09-30 流通股數，基本）", "十億股", None, "=0.936273/10-0.0005", None, "Derived", MOPS_BS + "：股本 936,273 千元 ÷ 面額 10＝93.627 百萬股；母公司暨子公司持有之庫藏股 500,000 股 → 流通 93.127 百萬股", "稀釋：員工酬勞與 CB 轉換未計（見 cb_conv）")
sec("F. 長期收斂（FY2030–FY2032）與目標價規則")
inp("tp_g", "收斂基準成長率（FY2032 營收年增；B 情境）", "%", 0.02, 0.03, 0.04, "Assumed", "永續成長率上限 3%（個股 DCF 標準規格）", "A＝本值＋2pt、C＝本值−2pt")
for s, d in (("A", 0.02), ("B", 0.0), ("C", -0.02)):
    inp(f"fade_g{s}", f"情境 {s}：FY2032 營收年增", "%", None, f"=tp_g+({d})", None, "Derived", "＝tp_g＋情境差（A＋2pt、B 0、C −2pt）", "—")
inp("opm_f", "營業利益率收斂係數（FY2032 目標＝FY2029 × 係數；C 取係數、B 取 (1＋係數) ÷ 2、A 不收斂）", "x", 0.75, 0.85, 0.95, "Assumed", "毛利率循環回落與同業競爭（Vertiv、台達電、Bloom 自製或第二供應商）", "—")
for s, v in (("A", 0.30), ("B", 0.50), ("C", 0.20)):
    inp(f"tp_w{s}", f"情境 {s} 權重", "%", None, v, None, "Assumed", "同 vrt、auras 慣例 0.3／0.5／0.2", "可在 In 頁調整")
inp("tp_w_dcf", "DCF 權重（Comparable 權重＝1 − 本值）", "%", 0.3, 0.5, 0.7, "Assumed", "個股 DCF 標準規格：DCF 與 Comparable 各半", "Sens：0.3／0.7")
inp("fx", "匯率（新台幣 ÷ 美元；市場換算用；份額以同一匯率校準，匯率在營收預測上相互抵銷，故不列範圍）", "NT$/US$", None, 32, None, "Derived", "與奇鋐、雙鴻、台達電模型相同（avc／auras In 頁 fx）", "高力約 85% 外銷（MoneyDJ 百科 2025），2025 年新台幣升值壓抑毛利率（公司）")
inp("px", "現價（2026-11-20 收盤）", "NT$", None, PX, None, "Verified", CLOSES, "12-04 收盤 1,305（較 11-20 +41.4%）；11-13 收盤 1,440；10 月盤中高點 1,800（理財周刊）")
inp("cons_tp", "市場共識目標價（賣方平均；3Q26 財報前）", "NT$", None, 1823, None, "Interested-party", SA_FC + "：目標價平均 1,823、中位數 1,950、區間 1,320–2,300", "第二來源：未找到（財報前共識，只作歷史對照；不作校準）", INC_SELL)
inp("cons_eps26", "共識 FY2026 EPS（3Q26 財報前）", "NT$", None, 20.74, None, "Interested-party", SA_FC + "：FY2026 EPS 平均 20.74（18.01–23.08）", "FY2027、FY2028 共識：未找到（資料商付費）", INC_SELL)
inp("cons_rev26", "共識 FY2026 營收（3Q26 財報前）", "NT$B", None, 13.5, None, "Interested-party", SA_FC + "：FY2026 營收平均 13.5（12.4–14.9）", "—", INC_SELL)
inp("cons_fpe", "資料商前瞻 P/E（2026-11-09 頁面價格 1,405）", "x", None, 45.21, None, "Interested-party", SA_ST + "：Forward PE 45.21、價格 1,405", "隱含前瞻 EPS 約 31.1；只作對帳", INC_SELL)
sec("G. 可轉換公司債（2026-10 完成；9-30 資產負債表尚未入帳，作期後事項處理）")
inp("cb_face", "國內第五、六次無擔保轉換公司債發行總額", "NT$B", None, 4.0, None, "Interested-party", UAN_CB + "：兩次合計 40 億元、金管會 2026-09-21 生效", FG1202 + "：CB 約 40 億元於 2026-10 完成（簡報主文為 10 月，問答為 3Q，兩者不一致；9-30 資產負債表應付公司債為 0，故採 10 月）", INC_MGMT)
inp("cb_cash", "CB 募得現金（扣發行成本後；進現金）", "NT$B", "=cb_face*0.98", "=cb_face*0.99", "=cb_face*0.995", "Assumed", "＝發行總額 × 0.99（發行成本約 1%，Assumed；區間 0.5%–2%，v0.1.3 補）", "票面利率、轉換價格、賣回條件：未找到（公開資訊觀測站重大訊息全文未取得）")
inp("cb_cp", "CB 轉換價格（僅 cb_conv＝1 時使用）", "NT$", 1500, 1800, 2100, "Assumed", "未找到。發行時股價約 1,500–1,800（10 月盤中高點 1,800；理財周刊），國內 CB 轉換溢價多在 100%–110% 的參考價之間", "價外：11-20 現價低於轉換價（In 頁 px）；規格 3a：價外列債務面額、不計股數；高於現價三倍才視為深度價內")
inp("cash_ac", "計入攤銷後成本金融資產（定期存款：流動 71＋非流動 28 百萬元）為現金（0＝不計；1＝計入）", "0/1", 0, 1, 1, "Verified", "高力 115 年第 3 季合併財報（官方 PDF，Gemini 留存）附註九 p.17：按攤銷後成本衡量之金融資產 流動 71,220、非流動 28,488 千元，皆為原始到期日逾 3 個月／一年之定期存款；附註三三 p.52「抵押之資產」只列土地 197,229、建築物 467,325 千元，金融資產未質押 → 計入現金（v0.1.3；Gemini A02-kaori-01）", "Sens：0（不計 0.0997）")
inp("cb_conv", "CB 視為已轉換（0＝債務；1＝轉換：債務減 cb_face、股數加 cb_face ÷ cb_cp）", "0/1", 0, 0, 1, "Assumed", "基準 0（價外，規格 3a）", "Sens：1")
inp("beta_u", "產業無槓桿 β：自算 TW 散熱／電源同業中位數，Blume 調整（0.67β＋0.33）", "x", "=beta_u-beta_du", "=0.67*1.30+0.33", "=beta_u+beta_du", "Analogy",
    "自算產業 β 表（2026-11-05 22:50；Yahoo Finance 含股利調整月收盤價 2021-11～2026-10，60 個月）：TW 散熱／電源同業 6 家（3017 3324 3653 2308 2301 6223）對 ^TWII 迴歸、Hamada 去槓桿、現金修正後中位數 1.30；Blume 調整 0.67 × 1.30＋0.33＝1.201",
    "同雙鴻、奇鋐模型（同次產業）。高力本身 β 1.68（stockanalysis 2026-11-09，5 年月報酬；資料商，第三方，非公司或承銷方）高於產業值，基準不採用（單一來源；方法判斷題 E）；Sens 低／高：β_u ∓ beta_du（0.3）")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "同 auras：β 敏感度改為 β_u ± 0.3", "—")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 股數 sh_v)", "與 WACC 權重同一口徑")

# 折現率與自由現金流（tools/fcff_dcf.py）
BANK = "3.510+0.072+0.976"
for _row in FD.in_rows(dict(
        date="2026-12-31", ccy="NT$", amt="NT$B", shu="十億股",
        stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=MOPS_BS + "；" + MDJ_BS,
                  div=(0, "Verified", "FY2025 現金股利每股 4.6 元已於 2026-03-27 除息、早於資產負債表日 2026-09-30（" + CT0226 + "），已反映在 9-30 現金；stub 期無待發放股利", "2026-09-30～12-31 無其他已宣告股利或買回（未找到公告）")),
        rf=(0.0198, "Trading Economics「Taiwan 10Y Bond Yield」：2026-11-04 1.98%（https://tradingeconomics.com/taiwan/government-bond-yield；同雙鴻、奇鋐模型）",
            "經濟日報 2026-08-21（https://money.udn.com/money/story/5613/9704659）：Bloomberg 經濟學家預期下半年接近 2%", "無風險利率（台灣 10 年期公債殖利率，2026-11-04）"),
        beta_fixed=("=beta_u_lo*(1+(1-tax_w)*(debt_v+lease_v)/(px*sh_v))", "=beta_u*(1+(1-tax_w)*(debt_v+lease_v)/(px*sh_v))", "=beta_u_hi*(1+(1-tax_w)*(debt_v+lease_v)/(px*sh_v))", "Derived",
                    "自算產業 β（TW 散熱／電源同業 6 家中位數；Yahoo 月報酬 2021-11～2026-10 對 ^TWII 迴歸、Hamada 去槓桿）；以本公司市值 D/E 與稅率重新加槓桿",
                    "Blume 調整 0.67β＋0.33。Sens 低／高（Analogy）：β_u ∓ beta_du（0.3），各自重新加槓桿"),
        crp=(0.0078, "Verified", "Damodaran「Country Default Spreads and Risk Premiums」2026-01-05 版（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html）：Taiwan（Aa3）CRP 0.78%", "非美國市場 ERP＝5%＋國家風險溢酬、不設股權成本下限（2026-11-05 規格）"),
        kd=("=rf+0.01", "Assumed", "台灣 10 年期公債＋1 個百分點（銀行借款利率與 CB 票面利率未揭露：未找到）", "負債占資本約 11%（含 CB），WACC 對 kd 不敏感"),
        tax_w=("=tax_f", "Derived", "＝In 頁 tax_f（1 − 稅後淨利 ÷ 稅前）", "前三季有效稅率約 22%（玩股網）"),
        debt=("=" + BANK + "+cb_face*(1-cb_conv)", "Verified",
              MDJ_BS + "：短期借款 3,510＋一年內到期長期負債 72＋銀行長期借款 976（百萬元）＋CB 發行總額 4,000（2026-10 期後事項，見 G 節；cb_conv＝1 時視為轉換不計債務）。9-30 無應付公司債、無應付商業本票", "規格 3a：債務用本金；銀行借款的未攤銷成本未列（未找到），以帳面近似"),
        lease=("=0.108+0.422", "Verified", MDJ_BS + "：租賃負債 流動 108＋非流動 422（百萬元）", "2025-12-31：22＋30（百萬元）；3Q26 使用權資產 529（新增廠房租賃）"),
        cash=("=3.140+cb_cash+cash_ac*(0.07122+0.028488)", "Verified", MDJ_BS + "：現金及約當現金 3,140（百萬元）＋ CB 募得現金（期後事項 cb_cash）＋按攤銷後成本衡量之金融資產（定期存款，流動 71.220＋非流動 28.488 百萬元；115Q3 附註九；附註三三未質押；cash_ac＝1，v0.1.3；Sens 不計）", "2025-12-31：1,677（百萬元）"),
        inv=("=0.534+0.206", "Verified", MDJ_BS + "：FVOCI 金融資產－非流動 534＋採權益法之長期股權投資 206（百萬元）；帳面計入評價（Sens 測不計）。攤銷後成本－非流動 28 為未質押定存，v0.1.3 起列入現金（見 cash_v），不在此重複", "2025-12-31：168＋0（百萬元）；權益法投資 206 為 2026 年新增（SMR 合資或其他：未找到）"),
        mi=(0.013, "Verified", MDJ_BS + "：非控制權益 13（百萬元）", "合併權益 5,653 − 母公司權益 5,640＝13"),
        dps=("=4.6*(0.0924829-0.0005)/sh_v", "Derived", "最近一次已發放的年度現金股利總額 ÷ 評價用股數（規格 3a）：" + CT0226 + "；總額＝4.6 × 流通股約 91.98 百萬股（2025-12-31 股本 924.829 百萬元 ÷ 面額 10 − 庫藏股 0.5 百萬股）＝423 百萬元",
             SA_IS + "：每股股利 FY2023 3.98、FY2024 4.00、FY2025 4.60"),
        sh=("=q_sh+cb_conv*cb_face/cb_cp", "Derived", "＝In 頁 q_sh（2026-09-30 流通股數，基本）＋ cb_conv × CB 發行總額 ÷ 轉換價（基準 cb_conv＝0）", "稀釋：員工酬勞與 RSU 未計（公司未揭露：未找到）"),
        fc_da=(None, 0.030, None, "Derived", SA_CF + "：折舊攤銷 FY2023 129.16、FY2024 158.94、FY2025 194.58（百萬元）÷ 營收 4,326／4,003／6,581＝3.0%／4.0%／3.0%", "TTM（2026-06）229.55 ÷ 9,807＝2.3%；新廠完工後折舊上升，區間 2.3%–4.0%"),
        fc_cx=(None, 0.13, None, "Assumed",
               "2026 年資本支出明顯高於 2025（約 3.1 億元；3Q 法說）：高雄橋科廠總投資 32.5 億元（2027 下半年投產、2028 底完工）、中壢自有地廠房（2027 底）、桃園三座租賃廠、新液冷廠（購地逾 8,000 坪與逾 4,000 坪既有廠房）、泰國廠（2027 起量產）；總額未揭露：未找到",
               "2026-09-30 預付設備款 8.29 億元、不動產廠房及設備 29.68 億元（MoneyDJ 資產負債表）；TTM（2026-06）資本支出 8.6 億元（stockanalysis，未讀全文）。已知專案：橋科廠 32.5 億元，加上中壢、泰國、新液冷廠等未揭露金額，三年合計粗估 60–70 億元，約為 FY2027–28 營收的 13%（Assumed）；Sens 另列 +5pt（fc_cx 案例）與 ±1pt（fc_cx_d）"),
        fc_cx_ss=("=cx_ss_B", "Derived", "長期穩態（FY2032）資本支出 ÷ 營收：每情境由終值假設推導（資本支出＝折舊＋營運資金增加＋ g ÷ RONIC × NOPAT，使最後一年 FCFF ÷ NOPAT＝1 − g ÷ RONIC；規格 v1.1 第 1 節）；本列顯示情境 B，A／C 見 DCF 頁「終值再投資」", "FY2029 起由近期比例線性收斂；不再是輸入"),
        fc_da_ss=(0.030, "Assumed", "長期穩態折舊攤銷占營收 3.0%（FY2023–FY2025 平均）", "區間 2.3%–4.0%（TTM 2.3%；FY2024 4.0%）；Sens 低／高"),
        fc_wc=(0.22, 0.28, 0.36, "Derived", SA_IS + "；" + MDJ_BS + "：營運資金＝應收帳款及票據＋存貨 − 應付帳款及票據：FY2024 1,512（37.8%）、FY2025 2,138（32.5%）、3Q26 3,684（年化 3Q 營收 24.6%）", "營運資金增加＝本值 × 營收增量；Sens 低／高 22%／36%（Assumed）"),
        )):
    rows.append(_row)
# FD.in_rows 的 kd、fc_da_ss 只有基準；補低／高區間（Assumed）並讓整本重算的覆寫（OVR）生效
for _i, _row in enumerate(rows):
    if _row[0] == "kd":
        _row = list(_row); _row[3] = "=kd-0.01"; _row[5] = "=kd+0.01"
        _row[3] = "=rf+0.01-0.01"; _row[5] = "=rf+0.01+0.01"
        if "kd" in OVR: _row[4] = {"@lo": _row[3], "@hi": _row[5]}.get(OVR["kd"], None) or float(OVR["kd"])
        _row[8] = _row[8] + "；區間 ±1 個百分點（Sens）"
        rows[_i] = tuple(_row)
    if _row[0] == "fc_da_ss":
        _row = list(_row); _row[3] = 0.023; _row[5] = 0.040
        if "fc_da_ss" in OVR: _row[4] = {"@lo": 0.023, "@hi": 0.040}.get(OVR["fc_da_ss"], None) or float(OVR["fc_da_ss"])
        rows[_i] = tuple(_row)

r = 4
INLAST = None
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__)   # 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
for srow in rows:
    if srow[0] == "sec":
        IN.cell(r, 1, srow[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, s1, s2 = srow[:9]
    inc = srow[9] if len(srow) > 9 else None
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for j, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            IN.cell(r, j, v)
            if not (isinstance(v, str) and v.startswith("=")): IN.cell(r, j).font = BLUE
    IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
    if inc: IN.cell(r, 10, inc)
    if tag == "Interested-party" and not inc: IN.cell(r, 10, INC_SELL)
    defname(key, f"In!$E${r}")
    if lo is not None: defname(key + "_lo", f"In!$D${r}")
    if hi is not None: defname(key + "_hi", f"In!$F${r}")
    INLAST = r; r += 1
FD.yellow(IN)
for col, w in zip("ABCDEFGHIJ", [12, 58, 10, 9, 11, 9, 18, 70, 70, 40]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"

# ---------------- Q：實績與 FY2026 錨點 ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績與 FY2026 錨點（十億新台幣；EPS 新台幣；股數十億股）。藍字＝輸入；黑字＝公式。實績取自玩股網轉載的合併財報科目（千元 ÷ 1,000,000）與公司揭露 EPS；4Q26 為假設。"
Q["A2"] = ("稅後淨利＝合併稅後淨利（歸屬母公司淨利於 1Q26 與合併相同；非控制權益權益 12.7 百萬元，淨利占比 < 1%，以合併稅後淨利近似歸屬母公司）。"
           "4Q26 營收＝3Q26 營收 ×（1＋q4g）；10 月已公布營收 15.16 億元（Yahoo 奇摩股市）。FY2026 錨點的 EPS 對共識（財報前）只作對帳。")
hdr(Q, 3, ["項目", "FY2025A", "1Q26（實績）", "2Q26（實績）", "3Q26（實績）", "4Q26（模型）", "FY2026 錨點", "標記", "來源1（公司）", "來源2／說明", "來源誘因"])
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", s1="—", s2="—", ann=None):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    if ann != "":
        Q[f"G{r}"] = ann or f"=SUM(C{r}:F{r})"; Q[f"G{r}"].number_format = fmt
    Q.cell(r, 8, tag); Q.cell(r, 9, s1); Q.cell(r, 10, s2)
    if tag == "Interested-party": Q.cell(r, 11, INC_MGMT)
S_Q = WG_IS
qrow(4, "營收", {"B": 6.580623, "C": 3.422971, "D": 2.305232, "E": 3.742709, "F": "=E4*(1+q4g)"}, s1=S_Q, s2="4Q26＝3Q26 × (1＋q4g)；月營收 1–10 月見 " + YTM + "（1Q 34.23、2Q 23.05、3Q 37.43 億元，與季報吻合）", tag="Verified")
qrow(5, "毛利", {"B": 1.798984, "C": 0.993397, "D": 0.599251, "E": 1.058572, "F": "=F4*q_gm"}, s1=S_Q, s2="FY2025 毛利率 27.3%（公司法說）；3Q26 28.28%（理財周刊）", tag="Verified")
qrow(6, "毛利率", {c: f"={c}5/{c}4" for c in "BCDEFG"}, fmt="0.0%", ann="", tag="Derived", s2="FY2025 27.3%；前三季 27.99%（理財周刊）")
qrow(7, "營業費用", {"B": "=B5-B8", "C": "=C5-C8", "D": "=D5-D8", "E": "=E5-E8", "F": "=F4*q_opx"}, tag="Derived", s1="毛利 − 營業利益", s2="4Q26＝營收 × In 頁 q_opx")
qrow(8, "營業利益", {"B": 1.023756, "C": 0.708890, "D": 0.298324, "E": 0.664280, "F": "=F5-F7"}, s1=S_Q, tag="Verified", s2="3Q26 營業利益率 17.75%、1Q26 20.71%、2Q26 12.94%（理財周刊）")
qrow(9, "營業利益率", {c: f"={c}8/{c}4" for c in "BCDEFG"}, fmt="0.0%", ann="", tag="Derived", s2="FY2025 15.6%")
qrow(10, "業外淨額", {"B": "=B11-B8", "C": "=C11-C8", "D": "=D11-D8", "E": "=E11-E8", "F": "=q_nop"}, tag="Derived", s1="稅前 − 營業利益", s2="4Q26＝In 頁 q_nop")
qrow(11, "稅前利益", {"B": 1.051805, "C": 0.760217, "D": 0.292686, "E": 0.667324, "F": "=F8+F10"}, s1=S_Q, tag="Verified", s2="—")
qrow(12, "所得稅（含非控制權益；稅前 − 稅後淨利）", {c: f"={c}11-{c}13" for c in "BCDE"} | {"F": "=F11-F13"}, tag="Derived", s1="稅前 − 稅後淨利", s2="—")
qrow(13, "稅後淨利（合併；歸屬母公司近似）", {"B": 0.829546, "C": 0.605668, "D": 0.200836, "E": 0.530117, "F": "=F11*q_nir"}, s1=S_Q, tag="Verified", s2="1Q26 歸屬母公司淨利 6.05 億元（時報 2026-05-08）；3Q26 稅後淨利 5.30 億元（理財周刊）")
qrow(14, "股數（十億股）", {"B": "=B13/B16", "C": "=C13/C16", "D": "=D13/D16", "E": "=E13/E16", "F": "=q_sh"}, ann="=(3*sh_9m+q_sh)/4", tag="Derived", s1="淨利 ÷ 公司揭露基本 EPS（加權）", s2="4Q26＝2026-09-30 流通股數；FY2026＝（3 × 1–3Q 加權＋4Q）÷ 4")
qrow(15, "EPS（基本）", {c: f"={c}13/{c}14" for c in "BCDEF"}, fmt="0.00", ann="=G13/G14", tag="Derived", s1="淨利 ÷ 股數", s2="口徑：基本；CB 五、六為價外，未計稀釋")
qrow(16, "  公司揭露 EPS（基本）", {"B": 9.07, "C": 6.54, "D": 2.16, "E": 5.70}, fmt="0.00", ann="", tag="Verified", s1="FY2025 9.07（時報 2026-02-26 董事會決議）；1Q26 6.54（時報 2026-05-08）；3Q26 5.70（理財周刊 2026-11-13）", s2="2Q26 2.16（stockanalysis；1H26 8.69 與 6.54＋2.16 差 0.01，四捨五入）")
qrow(17, "板式熱交換器（含加熱器與其他；公司揭露為比重）", {"B": "=B4*phe_25"}, ann="=G4*phe_26", tag="Interested-party", s1="FY2025 約 26%（MoneyDJ 百科）；FY2026＝In 頁 phe_26 × 營收（Assumed）", s2="公司只揭露比重（1H26 板式熱交換器 17.3%、熱能產品 82.7%）；金額：未找到")
qrow(18, "液冷（機櫃外；CDU、浸沒槽、熱交換；推導）", {"B": "=(B4-B17)*lcs_25"}, ann="=(G4-G17)*lcs_26", tag="Assumed", s1="（營收 − 板式熱交換器）× 液冷 ÷ 熱能產品（lcs）", s2="公司未揭露液冷金額；前三季「液冷略大於燃料電池」（3Q 法說，AI 摘要）")
qrow(19, "燃料電池（SOFC Hot Box；推導）", {"B": "=B4-B17-B18"}, ann="=G4-G17-G18", tag="Assumed", s1="（營收 − 板式熱交換器）− 液冷", s2="熱能產品減液冷的餘額；主要客戶 Bloom Energy（公司不揭露客戶名；MoneyDJ 百科、富果 2026-03 轉述）")
Q.cell(21, 1, "FY2026 錨點的檢查（參考；校準未使用共識）").font = BOLD
for rr, lab, f, fm in ((22, "FY2026 營收年增", "=G4/B4-1", "0.0%"), (23, "FY2026 營業費用年增 ÷ 營收年增（In 頁 phi 的依據）", "=(G7/B7-1)/(G4/B4-1)", "0.00"),
                       (24, "FY2026 營收 ÷ 共識（財報前）− 1", "=G4/cons_rev26-1", "0.0%"), (25, "FY2026 EPS ÷ 共識（財報前）− 1", "=G15/cons_eps26-1", "0.0%"),
                       (26, "核對（應為 0）：1Q＋2Q＋3Q 稅後淨利 − 前三季累計（ytd_ni）", "=C13+D13+E13-ytd_ni", "0.000"),
                       (27, "1–3Q26 EPS（模型股數）− 公司揭露 14.39", "=(C13+D13+E13)/sh_9m-ytd_eps", "0.00"),
                       (28, "10 月營收 15.16 億 × 3 ÷ 4Q26 模型營收 − 1（參考；Yahoo 奇摩股市）", "=1.51607*3/F4-1", "0.0%"),
                       (29, "核對（應為 0）：FY2026 板式熱交換器＋液冷＋燃料電池 − 營收", "=G17+G18+G19-G4", "0.000"),
                       (30, "核對（應為 0）：FY2025 板式熱交換器＋液冷＋燃料電池 − 營收", "=B17+B18+B19-B4", "0.000")):
    Q.cell(rr, 1, lab); Q[f"B{rr}"] = f; Q[f"B{rr}"].number_format = fm
for nm, rr in (("rev", 4), ("gp", 5), ("opx", 7), ("oi", 8), ("nop", 10), ("pt", 11), ("tax", 12), ("ni", 13), ("sh", 14), ("eps", 15), ("phe", 17), ("lc", 18), ("fc", 19)):
    defname(f"a25_{nm}", f"Q!$B${rr}"); defname(f"a26_{nm}", f"Q!$G${rr}")
Q.column_dimensions["A"].width = 60
for c in "BCDEFG": Q.column_dimensions[c].width = 14
Q.column_dimensions["H"].width = 16; Q.column_dimensions["I"].width = 90; Q.column_dimensions["J"].width = 60
Q.freeze_panes = "B4"

# ---------------- Hist：歷史財務（FY2023–FY2025） ----------------
HS = wb.create_sheet("Hist")
HS["A1"] = "Hist — 歷史財務（十億新台幣；EPS 新台幣；FY2023–FY2025；各季合併損益取自玩股網，加總為年度）。"
hdr(HS, 3, ["項目", "FY2023A", "FY2024A", "FY2025A", "標記", "來源", "說明"])
H_SRC = WG_IS + "（四季加總）；EPS、折舊攤銷、資本支出：" + SA_IS + "；" + SA_CF
HDATA = [("營收", (4.325671, 4.003440, 6.580623)), ("毛利", (1.223949, 1.194850, 1.798984)), ("營業利益", (0.711438, 0.646557, 1.023756)), ("稅前利益", (0.729646, 0.749909, 1.051805)),
         ("所得稅（稅前 − 稅後淨利）", (0.153120, 0.156865, 0.222259)), ("稅後淨利", (0.576526, 0.593044, 0.829546)), ("股數（十億股；淨利 ÷ 公司 EPS）", (0.576526 / 6.44, 0.593044 / 6.56, 0.829546 / 9.07)),
         ("折舊攤銷（現金流量表）", (0.12916, 0.15894, 0.19458)), ("資本支出", (0.34885, 0.19025, 0.31304)), ("公司揭露 EPS（基本）", (6.44, 6.56, 9.07))]
for i, (lab, vals) in enumerate(HDATA, 4):
    HS.cell(i, 1, lab)
    for j, v in enumerate(vals):
        c = HS.cell(i, 2 + j, v); c.font = BLUE; c.number_format = "0.0000" if "股數" in lab else ("0.00" if "EPS" in lab else "#,##0.000")
    HS.cell(i, 5, "Derived" if ("股數" in lab or "所得稅" in lab) else "Verified"); HS.cell(i, 6, H_SRC)
for rr in (4, 5, 6, 7, 9, 10, 11, 12, 13):
    HS.cell(rr, 7, "")
HS.cell(14, 1, "EPS（計算值＝淨利 ÷ 股數）"); HS.cell(15, 1, "毛利率"); HS.cell(16, 1, "營業利益率"); HS.cell(17, 1, "營業費用（毛利 − 營業利益）")
for j in range(3):
    L = "BCD"[j]
    HS[f"{L}14"] = f"={L}9/{L}10"; HS[f"{L}14"].number_format = "0.00"
    HS[f"{L}15"] = f"={L}5/{L}4"; HS[f"{L}15"].number_format = "0.0%"
    HS[f"{L}16"] = f"={L}6/{L}4"; HS[f"{L}16"].number_format = "0.0%"
    HS[f"{L}17"] = f"={L}5-{L}6"; HS[f"{L}17"].number_format = "#,##0.000"
for rr in (14, 15, 16, 17): HS.cell(rr, 5, "Derived")
HS.cell(14, 7, "FY2023 EPS 6.44、FY2024 6.56、FY2025 9.07（基本；公司；FY2024 依 114 年度財報綜合損益表 p.10 比較欄，稀釋 6.35，v0.1.3 更正原誤填的稀釋值；FY2025 見時報 2026-02-26）。股數為淨利 ÷ 公司基本 EPS 的加權股數")
HS.cell(19, 1, "FY2025 稅後淨利 8.295 億元（公司董事會決議稿：8.29 億）、營收 65.81 億元（玩股網四季加總 65.806；stockanalysis 6,581）吻合。")
HS.column_dimensions["A"].width = 40; HS.column_dimensions["F"].width = 90
# ---------------- Units：上游市場與份額 ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — 上游市場（Wattonomics v0.5.0，US$B）與高力份額（本專案推導；份額＝高力該產品線營收 ÷ 市場，Derived）"
UN["A2"] = ("邊界：Wattonomics 設施冷卻只含機櫃外（CDU、冰水機、CRAH、浸沒槽、熱交換）；機櫃內（冷板、機櫃內歧管）屬 IT 端。高力液冷產品線兩者都有（機櫃內：In-Rack CDU、機架分歧管；機櫃外：In-Row CDU、浸沒、後門熱交換器；工商時報 2024-06、Computex 2025），營收拆分未揭露：未找到。"
            "基準把液冷營收全數讀機櫃外設施冷卻市場（lc_in＝0）；機櫃內占比 lc_in（Assumed，0–30%）的部分改讀 Siliconomics AI 液冷市場成長指數（下列 mk_liq）。Siliconomics 市占表的殘差已含高力，份額不寫回上游。"
            "燃料電池讀 Wattonomics 的自建發電設備支出（不分技術別）；份額是「高力 Hot Box 營收 ÷ 全部自建發電設備支出」，只是校準比例，不代表高力供應整個自建發電市場。"
            "Wattonomics 2030–2032 的新增容量下降，本模型 FY2030 起不讀市場而用收斂法（見 PL 說明）。")
hdr(UN, 3, ["項目", "單位", "2025", "2026", "2027", "2028", "2029", "說明"])
UC = {2025: "C", 2026: "D", 2027: "E", 2028: "F", 2029: "G"}
UN.cell(4, 1, "機房設施支出：冷卻（機櫃外）"); UN.cell(4, 2, "US$B"); UN.cell(5, 1, "自建發電設備支出（表後發電）"); UN.cell(5, 2, "US$B")
UN.cell(6, 1, "冷卻市場年增"); UN.cell(6, 2, "%"); UN.cell(7, 1, "自建發電市場年增"); UN.cell(7, 2, "%")
UN.cell(8, 1, "Wattonomics 設施支出合計（含發電、土建、人工等，只作對照）"); UN.cell(8, 2, "US$B")
for y, c in UC.items():
    UN[f"{c}4"] = f"=mk_cool_{y % 100}"; UN[f"{c}5"] = f"=mk_self_{y % 100}"
    UN[f"{c}8"] = WN[f"WIF_Spend_fac_sum_{y}"]; UN[f"{c}8"].font = BLUE
    for rr_ in (4, 5, 8): UN[f"{c}{rr_}"].number_format = "#,##0.00"
    if y > 2025:
        p = chr(ord(c) - 1)
        UN[f"{c}6"] = f"={c}4/{p}4-1"; UN[f"{c}7"] = f"={c}5/{p}5-1"
        for rr_ in (6, 7): UN[f"{c}{rr_}"].number_format = "0.0%"
UN.cell(8, 8, f"{WATT}：names.WIF_Spend_fac_sum_<年>（Derived）")
UN.cell(9, 1, "高力液冷營收（Q 頁；US$B，÷ fx）"); UN.cell(9, 2, "US$B"); UN["C9"] = "=a25_lc/fx"; UN["D9"] = "=a26_lc/fx"
UN.cell(10, 1, "高力液冷份額（機櫃外部分 ÷ 冷卻市場；Derived）"); UN.cell(10, 2, "%"); UN["C10"] = "=C9*(1-lc_in)/C4"; UN["D10"] = "=D9*(1-lc_in)/D4"
UN.cell(11, 1, "高力燃料電池營收（Q 頁；US$B，÷ fx）"); UN.cell(11, 2, "US$B"); UN["C11"] = "=a25_fc/fx"; UN["D11"] = "=a26_fc/fx"
UN.cell(12, 1, "高力燃料電池份額（÷ 自建發電設備支出；Derived）"); UN.cell(12, 2, "%"); UN["C12"] = "=C11/C5"; UN["D12"] = "=D11/D5"
UN.cell(13, 1, "高力液冷＋燃料電池營收 ÷ Wattonomics 設施支出合計（對照）"); UN["C13"] = "=(C9+C11)/C8"; UN["D13"] = "=(D9+D11)/D8"
for c in "CD":
    for rr_ in (9, 11): UN[f"{c}{rr_}"].number_format = "#,##0.000"
    for rr_ in (10, 12, 13): UN[f"{c}{rr_}"].number_format = "0.00%"
UN.cell(10, 8, "FY2025 份額為 FY2025 推導液冷（lcs_25 × 熱能產品）÷ 2025 市場；2025 市場以裝機年度計支出，高力於出貨認列，兩者有時差")
UN.cell(12, 8, "Bloom Energy 2026 營收指引 4.4–4.6 十億美元（Wattonomics 證據檔）：高力燃料電池營收 ÷ Bloom 營收見 Recon（Interested-party 對帳，不進模型）")
UN.column_dimensions["A"].width = 62; UN.column_dimensions["H"].width = 90
for c in "CDEFG": UN.column_dimensions[c].width = 12

# ---------------- PL：三情境引擎（FY2025A–FY2032） ----------------
PL = wb.create_sheet("PL")
YR = (2025, 2026, 2027, 2028, 2029, 2030, 2031, 2032)
FC = {y: "CDEFGHIJ"[i] for i, y in enumerate(YR)}
HEAD = ["項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"]
SCN_T = {"A": "情境 A：樂觀（設施冷卻 2028 ×1.10、2029 ×1.15；自建發電同；份額相對值取 A 驅動）", "B": "情境 B：基準（Wattonomics 基準原值）", "C": "情境 C：保守（設施冷卻 2028 ×0.80、2029 ×0.65；自建發電 ×0.75、×0.55）"}
def engine(ws, r0, title, s):
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, HEAD); r += 1
    def row(key, label, unit, fs, fmt="#,##0.000", note=""):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit)
        for y, f in fs.items():
            c = ws[f"{FC[y]}{r}"]; c.value = f; c.number_format = fmt
        ws.cell(r, 11, note); R[key] = r; r += 1
    umc = {2027: "1", 2028: f"um28_{s}*mk_adj", 2029: f"um29_{s}*mk_adj"}
    umf = {2027: "1", 2028: f"uf28_{s}*mf_adj", 2029: f"uf29_{s}*mf_adj"}
    Y3 = (2027, 2028, 2029)
    row("mkc", "冷卻市場（Wattonomics 機櫃外）× 情境倍數", "US$B", {2025: "=Units!C4", 2026: "=Units!D4", **{y: f"=Units!{UC[y]}4*{umc[y]}" for y in Y3}}, "#,##0.00", "FY2030 起不讀市場（收斂法）")
    row("mkf", "自建發電設備市場（Wattonomics）× 情境倍數", "US$B", {2025: "=Units!C5", 2026: "=Units!D5", **{y: f"=Units!{UC[y]}5*{umf[y]}" for y in Y3}}, "#,##0.00", "FY2030 起不讀市場（收斂法）")
    row("shl0", "高力液冷份額（FY2026 校準；機櫃外部分）", "%", {2026: f"=a26_lc*(1-lc_in)/fx/D{R['mkc']}"}, "0.00%", "Derived：機櫃外液冷營收（US$）÷ 冷卻市場（機櫃內占比 lc_in 基準 0）")
    row("lidx", "AI 液冷市場成長指數（機櫃內；Siliconomics，÷ 2026）", "x", {2026: "=1", **{y: f"=mk_liq_{y % 100}/mk_liq_26" for y in (2027, 2028, 2029)}}, "0.000", "只用於機櫃內部分（lc_in）；基準 lc_in＝0 時不進輸出")
    row("rell", "液冷份額相對值（÷ FY2026）", "x", {2026: "=1", **{y: f"=rel_lc_{y % 100}" for y in Y3}}, "0.00")
    row("lc", "液冷營收（機櫃外＋機櫃內）", "NT$B", {2025: "=a25_lc", 2026: "=a26_lc", **{y: f"={FC[y]}{R['mkc']}*fx*$D${R['shl0']}*{FC[y]}{R['rell']}+$D${r}*lc_in*{FC[y]}{R['lidx']}*{FC[y]}{R['rell']}" for y in Y3}}, "#,##0.000", "＝機櫃外（冷卻市場 × 匯率 × 份額）＋機櫃內（FY2026 液冷營收 × lc_in × AI 液冷市場成長指數 × 份額相對值）；基準 lc_in＝0（命題驅動之一）")
    row("shf0", "高力燃料電池份額（FY2026 校準）", "%", {2026: f"=a26_fc/fx/D{R['mkf']}"}, "0.00%", "Derived：燃料電池營收（US$）÷ 自建發電設備支出")
    row("relf", "燃料電池份額相對值（÷ FY2026）", "x", {2026: "=1", **{y: f"=rel_fc_{y % 100}" for y in Y3}}, "0.00")
    row("fc", "燃料電池營收（Hot Box；Bloom Energy SOFC）", "NT$B", {2025: "=a25_fc", 2026: "=a26_fc", **{y: f"={FC[y]}{R['mkf']}*fx*$D${R['shf0']}*{FC[y]}{R['relf']}" for y in Y3}}, "#,##0.000", "＝自建發電市場 × 匯率 × 份額（命題驅動之二）")
    row("phe", "板式熱交換器（含加熱器與其他）", "NT$B", {2025: "=a25_phe", 2026: "=a26_phe", **{y: f"={FC[y - 1]}{r}*(1+g_phe_{y % 100})" for y in Y3}}, "#,##0.000", "無上游基準：個股 Assumed 成長率")
    gR = r + 1
    row("rev", "營收", "NT$B", {2025: "=a25_rev", 2026: "=a26_rev", **{y: f"={FC[y]}{R['lc']}+{FC[y]}{R['fc']}+{FC[y]}{R['phe']}" for y in Y3}, **{y: f"={FC[y - 1]}{r}*(1+{FC[y]}{gR})" for y in (2030, 2031, 2032)}}, "#,##0.000",
        "FY2027–FY2029＝液冷＋燃料電池＋板式熱交換器；FY2030 起收斂法：年增由 FY2029 線性收斂到 fade_g")
    row("g", "  營收年增", "%", {y: f"={FC[y]}{R['rev']}/{FC[y - 1]}{R['rev']}-1" for y in (2026, 2027, 2028, 2029)} | {y: f"=$G${gR}+(fade_g{s}-$G${gR})*{y - 2029}/3" for y in (2030, 2031, 2032)}, "0.0%")
    row("dcs", "  液冷＋燃料電池 ÷ 營收", "%", {y: f"=({FC[y]}{R['lc']}+{FC[y]}{R['fc']})/{FC[y]}{R['rev']}" for y in (2025, 2026, 2027, 2028, 2029)}, "0.0%")
    row("gm", "毛利率", "%", {2025: "=a25_gp/a25_rev", 2026: "=a26_gp/a26_rev", **{y: f"=$D${r}+gm_x+gms_{s}" for y in Y3}, **{y: f"=$G${r}" for y in (2030, 2031, 2032)}}, "0.0%", "FY2027 起＝FY2026 錨點毛利率＋gm_x＋情境加減；FY2030 起維持 FY2029")
    row("gp", "毛利", "NT$B", {y: f"={FC[y]}{R['rev']}*{FC[y]}{R['gm']}" for y in YR}, "#,##0.000")
    ws[f"C{R['gp']}"] = "=a25_gp"; ws[f"D{R['gp']}"] = "=a26_gp"
    oiR = r + 1
    row("opb", "營業費用（基準路徑）", "NT$B", {2025: "=a25_opx", 2026: "=a26_opx", **{y: f"={FC[y - 1]}{r}*(1+MAX(0,phi*{FC[y]}{R['g']}))" for y in Y3}}, "#,##0.000")
    row("opx", "營業費用", "NT$B", {2025: f"=C{R['opb']}", 2026: f"=D{R['opb']}", **{y: f"={FC[y]}{R['opb']}+opx_adj*{FC[y]}{R['rev']}" for y in Y3}, **{y: f"={FC[y]}{R['gp']}-{FC[y]}{oiR + 1}" for y in (2030, 2031, 2032)}}, "#,##0.000")
    omR = r + 1
    row("oi", "營業利益", "NT$B", {y: f"={FC[y]}{R['gp']}-{FC[y]}{R['opx']}" for y in (2025, 2026, 2027, 2028, 2029)} | {y: f"={FC[y]}{R['rev']}*{FC[y]}{omR}" for y in (2030, 2031, 2032)}, "#,##0.000")
    tm = {"A": f"=$G${omR}", "B": f"=$G${omR}*(1+opm_f)/2", "C": f"=$G${omR}*opm_f"}[s]
    row("opm", "營業利益率", "%", {y: f"={FC[y]}{R['oi']}/{FC[y]}{R['rev']}" for y in (2025, 2026, 2027, 2028, 2029)} | {y: f"=$G${omR}+($J${r + 1}-$G${omR})*{y - 2029}/3" for y in (2030, 2031, 2032)}, "0.0%", "FY2030 起由 FY2029 線性收斂到 FY2032 目標")
    row("tm", "  FY2032 營業利益率目標", "%", {2032: tm}, "0.0%", {"A": "不收斂（＝FY2029）", "B": "FY2029 與 FY2029 × 收斂係數的中點", "C": "FY2029 × 收斂係數"}[s])
    row("nop", "業外淨額", "NT$B", {2025: "=a25_nop", 2026: "=a26_nop", **{y: "=nop_f" for y in YR[2:]}}, "#,##0.000")
    row("pbt", "稅前利益", "NT$B", {y: f"={FC[y]}{R['oi']}+{FC[y]}{R['nop']}" for y in YR}, "#,##0.000")
    row("ni", "稅後淨利（歸屬母公司近似）", "NT$B", {2025: "=a25_ni", 2026: "=a26_ni", **{y: f"={FC[y]}{R['pbt']}*nir_f" for y in YR[2:]}}, "#,##0.000")
    row("tax", "所得稅（含非控制權益）", "NT$B", {y: f"={FC[y]}{R['pbt']}-{FC[y]}{R['ni']}" for y in YR}, "#,##0.000")
    row("nim", "  淨利率", "%", {y: f"={FC[y]}{R['ni']}/{FC[y]}{R['rev']}" for y in YR}, "0.0%")
    row("sh_", "股數", "十億股", {2025: "=a25_sh", 2026: "=a26_sh", 2027: f"=q_sh*(1+sh_g)", **{y: f"={FC[y - 1]}{r}*(1+sh_g)" for y in YR[3:]}}, "0.0000", "FY2027 起以 2026-09-30 流通股數 q_sh 為底（未計 CB 轉換）")
    row("eps", "EPS", "NT$", {y: f"={FC[y]}{R['ni']}/{FC[y]}{R['sh_']}" for y in YR}, "0.00")
    row("epsg", "  EPS 年增", "%", {y: f"={FC[y]}{R['eps']}/{FC[y - 1]}{R['eps']}-1" for y in YR[1:]}, "0.0%")
    row("chk", "檢查：FY2026 營收（情境值）− 錨點（應為 0）", "NT$B", {2026: f"=D{R['rev']}-a26_rev"}, "0.0000")
    row("chk2", "檢查：FY2026 三產品線加總 − 營收（應為 0）", "NT$B", {2026: f"=D{R['lc']}+D{R['fc']}+D{R['phe']}-D{R['rev']}", 2025: f"=C{R['lc']}+C{R['fc']}+C{R['phe']}-C{R['rev']}"}, "0.0000")
    R["end"] = r
    return R
PB = {}; r0 = 70
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], s)
    r0 = PB[s]["end"] + 2
PL["A1"] = ("PL — 高力損益（十億新台幣；EPS 新台幣；稅後淨利近似歸屬母公司）。FY2025A 實績、FY2026 錨點（1Q–3Q 財報實績＋4Q 假設）、FY2027–FY2029 由上游市場 × 份額（液冷、燃料電池）與板式熱交換器成長率推導、"
            "FY2030–FY2032 收斂法（灰底＝非驅動因子推導）。FY(t)＝CY(t)。三情境各一個完整區塊（第 70 列起）。")
hdr(PL, 3, HEAD)
sr = 4; SUMR = {}
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in (("rev", "營收", "NT$B", "#,##0.0"), ("g", "  營收年增", "%", "0.0%"), ("lc", "  液冷營收", "NT$B", "#,##0.0"), ("fc", "  燃料電池營收", "NT$B", "#,##0.0"),
                                ("phe", "  板式熱交換器（含加熱器與其他）", "NT$B", "#,##0.0"), ("gm", "毛利率", "%", "0.0%"), ("opm", "營業利益率", "%", "0.0%"), ("ni", "稅後淨利", "NT$B", "#,##0.00"),
                                ("eps", "EPS", "NT$", "0.00"), ("epsg", "  EPS 年增", "%", "0.0%")):
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in YR:
            if key in ("g", "epsg") and y == 2025: continue
            if key in ("lc", "fc", "phe") and y > 2029: continue
            PL[f"{FC[y]}{sr}"] = f"={FC[y]}{PB[s][key]}"; PL[f"{FC[y]}{sr}"].number_format = fmt
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
assert sr < 70, sr
grey = PatternFill("solid", fgColor="E7E6E6")
for rr in range(4, 70):
    for y in (2030, 2031, 2032):
        if PL[f"{FC[y]}{rr}"].value is not None: PL[f"{FC[y]}{rr}"].fill = grey
PL.column_dimensions["A"].width = 62; PL.column_dimensions["B"].width = 10; PL.column_dimensions["K"].width = 70
for c in "CDEFGHIJ": PL.column_dimensions[c].width = 14
# 標準損益表（情境 B；IFRS；FY2023A–FY2032E）
SR0 = PB["C"]["end"] + 3
PL.cell(SR0 - 1, 1, "標準損益表（IFRS 合併口徑，十億新台幣；EPS 為新台幣）：FY2023A–FY2025A 實績（Hist 頁）、FY2026E 錨點年、FY2027E–FY2032E 情境 B（基準）；高力公布 IFRS 合併財報，無 Non-GAAP 調整").font = BOLD
SH = ["項目", "單位", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"]
hdr(PL, SR0, SH)
SL = [("營收", "NT$B"), ("營收年增率", "%"), ("營業成本", "NT$B"), ("毛利", "NT$B"), ("毛利率", "%"), ("營業費用", "NT$B"), ("營業利益", "NT$B"), ("營業利益率", "%"),
      ("其他收入（業外淨額）", "NT$B"), ("稅前利益", "NT$B"), ("所得稅", "NT$B"), ("稅後淨利", "NT$B"), ("淨利率", "%"), ("EPS（基本）", "NT$"), ("淨利年增率", "%")]
SRW = {lab: SR0 + 1 + i for i, (lab, _) in enumerate(SL)}
for lab, unit in SL:
    PL.cell(SRW[lab], 1, lab); PL.cell(SRW[lab], 2, unit)
BM = PB["B"]; col = lambda i: chr(ord("C") + i)
for i in range(10):
    c = col(i)
    if i < 3:
        h = "BCD"[i]
        src = {"營收": f"=Hist!{h}4", "營業成本": f"=Hist!{h}4-Hist!{h}5", "毛利": f"=Hist!{h}5", "營業費用": f"=Hist!{h}17", "營業利益": f"=Hist!{h}6", "其他收入（業外淨額）": f"=Hist!{h}7-Hist!{h}6",
               "稅前利益": f"=Hist!{h}7", "所得稅": f"=Hist!{h}8", "稅後淨利": f"=Hist!{h}9", "EPS（基本）": f"=Hist!{h}14"}
    else:
        e = FC[2026 + (i - 3)]
        src = {"營收": f"={e}{BM['rev']}", "營業成本": f"={e}{BM['rev']}-{e}{BM['gp']}", "毛利": f"={e}{BM['gp']}", "營業費用": f"={e}{BM['opx']}", "營業利益": f"={e}{BM['oi']}", "其他收入（業外淨額）": f"={e}{BM['nop']}",
               "稅前利益": f"={e}{BM['pbt']}", "所得稅": f"={e}{BM['tax']}", "稅後淨利": f"={e}{BM['ni']}", "EPS（基本）": f"={e}{BM['eps']}"}
    for lab, f in src.items(): PL[f"{c}{SRW[lab]}"] = f
    PL[f"{c}{SRW['毛利率']}"] = f"={c}{SRW['毛利']}/{c}{SRW['營收']}"
    PL[f"{c}{SRW['營業利益率']}"] = f"={c}{SRW['營業利益']}/{c}{SRW['營收']}"
    PL[f"{c}{SRW['淨利率']}"] = f"={c}{SRW['稅後淨利']}/{c}{SRW['營收']}"
    if i > 0:
        p = col(i - 1)
        PL[f"{c}{SRW['營收年增率']}"] = f"={c}{SRW['營收']}/{p}{SRW['營收']}-1"
        PL[f"{c}{SRW['淨利年增率']}"] = f"={c}{SRW['稅後淨利']}/{p}{SRW['稅後淨利']}-1"
    for lab, unit in SL:
        PL[f"{c}{SRW[lab]}"].number_format = "0.0%" if unit == "%" else ("0.00" if unit == "NT$" else "#,##0.000")
SCHK = SR0 + len(SL) + 2
PL.cell(SCHK, 1, "檢查：標準損益表恆等式（毛利 − 營業費用 − 營業利益；稅前 − 所得稅 − 稅後淨利；應為 0）")
for i in range(10):
    c = col(i); PL[f"{c}{SCHK}"] = f"=({c}{SRW['毛利']}-{c}{SRW['營業費用']}-{c}{SRW['營業利益']})+({c}{SRW['稅前利益']}-{c}{SRW['所得稅']}-{c}{SRW['稅後淨利']})"; PL[f"{c}{SCHK}"].number_format = "0.000"
PL.cell(SCHK + 1, 1, "檢查：標準損益表 FY2027E 營收 − 情境 B 摘要（應為 0）"); PL[f"G{SCHK + 1}"] = f"=G{SRW['營收']}-E{SUMR[('B', 'rev')]}"; PL[f"G{SCHK + 1}"].number_format = "0.000"
PL.cell(SCHK + 2, 1, "FY2025A 標準損益表稅後淨利 − Q 頁（應為 0）"); PL[f"E{SCHK + 2}"] = f"=E{SRW['稅後淨利']}-a25_ni"; PL[f"E{SCHK + 2}"].number_format = "0.000"
PL.cell(SCHK + 3, 1, "公司揭露的產品組（FY2025；比重為 Interested-party，金額＝比重 × 營收；欄位同標準損益表，E 欄＝FY2025A）").font = BOLD
SEG = (("板式熱交換器", "=a25_phe"), ("熱能產品（液冷＋燃料電池）", "=a25_rev-a25_phe"))
for k, (nm, v) in enumerate(SEG, SCHK + 4):
    PL.cell(k, 1, nm); PL.cell(k, 2, "NT$B"); c = PL.cell(k, 5, v); c.number_format = "#,##0.000"
    PL.cell(k, 12, "MoneyDJ 百科（2025 年熱能產品約 74%、板式熱交換器約 26%）；公司未揭露金額")
SEGR = SCHK + 4
PL.cell(SEGR + 2, 1, "檢查：產品組合計 − 合併營收（FY2025 實績）"); PL[f"E{SEGR + 2}"] = f"=E{SEGR}+E{SEGR + 1}-E{SRW['營收']}"; PL[f"E{SEGR + 2}"].number_format = "0.000"
PL.cell(SEGR + 3, 1, "液冷與燃料電池為熱能產品之下的推導子列（本模型命題；公司未揭露金額）；板式熱交換器含加熱器與其他（公司未單列）；年度報告分部（IFRS 8）原文：未取得")
PL.cell(SEGR + 4, 1, "液冷（機櫃外；情境 B，推導）"); PL.cell(SEGR + 5, 1, "燃料電池（Hot Box；情境 B，推導）"); PL.cell(SEGR + 6, 1, "板式熱交換器（含加熱器與其他；情境 B）")
for y in (2025, 2026, 2027, 2028, 2029):
    PL[f"{FC[y]}{SEGR + 4}"] = f"={FC[y]}{BM['lc']}"; PL[f"{FC[y]}{SEGR + 5}"] = f"={FC[y]}{BM['fc']}"; PL[f"{FC[y]}{SEGR + 6}"] = f"={FC[y]}{BM['phe']}"
    for k in (4, 5, 6): PL[f"{FC[y]}{SEGR + k}"].number_format = "#,##0.000"
PL.cell(SEGR + 7, 1, "檢查：熱能產品（液冷＋燃料電池）子列合計 − 熱能產品（FY2025；應為 0）"); PL[f"E{SEGR + 7}"] = f"=C{SEGR + 4}+C{SEGR + 5}-E{SEGR + 1}"; PL[f"E{SEGR + 7}"].number_format = "0.000"
PL.freeze_panes = "C4"
exec(open(os.path.join(HERE, "build_part2.py"), encoding="utf-8").read())
