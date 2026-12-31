# 越疆 Dobot（深圳市越疆科技，2432.HK）個股模型 v0.1 — AI實體應用 Project（線 2a 工業機器人：協作；另涉及線 2b 人形與具身智能）
# 用法：python3 physical_ai/dobot/build_dobot.py
#   → 建置、整本重算 Sens 與反解、輸出 dist/ 成品、README.md、sens.json、segments.json、HTML，並跑核對程式
#   --base-only 只算基準並列印；--post 沿用 sens.json 只重跑展示層、核對與 README
# 會計年度＝曆年（12 月決算；國際財務報告準則，合併）。金額：百萬元人民幣；股數：百萬股；EPS：人民幣元；股價與目標價：港元。
# 結構：README、In、Hist、PL（三情境：命題模組→產品別營收→標準損益表→現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 線層級變數：全球協作機器人裝機讀 physical_ai/lines/industrial_robot/dist/ 的「下游取數」頁；全球人形出貨與全尺寸售價路徑讀
#   physical_ai/lines/humanoid/dist/ 的「下游取數」頁（依代號取數，值抄入「對帳」頁並寫明儲存格）。
# 本工作適用《高不確定性預估工作原則》（docs/plan/高不確定性預估工作原則.md）：公司仍虧損、扭虧時點未發生；超出已揭露實績的份額、
#   售價、毛利率、費用路徑一律標 Assumed 並給區間，結論寫成條件式並反解評等邊界。
import sys, os, json, subprocess, shutil, hashlib, tempfile, glob
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261231"
NAME = f"{DATE}_越疆個股模型_{VER}.xlsx"
OUT = os.path.join(HERE, "dist", NAME)
TMP = os.path.join(tempfile.gettempdir(), "dobot_build")
LO = ["soffice", "-env:UserInstallation=file://" + os.path.join(tempfile.gettempdir(), "lo_dobot_profile"), "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML"]
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
LINE_COL = {"A": "E", "B": "D", "C": "C"}   # 對帳頁欄：C 線低、D 線基準、E 線高 → 本模型情境 C／B／A

# ---------------- 出處 ----------------
AR = "越疆 2025 年度業績公告（2026-03-30；國際財務報告準則）https://stockn.xueqiu.com/02432/20260330706432.pdf"
SA = "stockanalysis.com（資料商；S&P Global 彙整法定財報；讀取 2026-11-29）"
SA_IS = SA + " 損益表頁 https://stockanalysis.com/quote/hkg/2432/financials/income-statement/"
SA_H = SA + " 半年度損益頁（最新欄 2026-06-30）https://stockanalysis.com/quote/hkg/2432/financials/income-statement/?p=quarterly"
SA_BS = SA + " 資產負債表頁（最新欄 2026-06-30）https://stockanalysis.com/quote/hkg/2432/financials/balance-sheet/"
SA_CF = SA + " 現金流量表頁 https://stockanalysis.com/quote/hkg/2432/financials/cash-flow-statement/"
SA_ST = SA + " statistics 頁（頁面日期 2026-09-21）https://stockanalysis.com/quote/hkg/2432/statistics/"
SA_FC = SA + " forecast 頁（頁面日期 2026-10-13；預估更新 2026-08-26）https://stockanalysis.com/quote/hkg/2432/forecast/"
SINA = "新浪財經 2026-08-28（引 2026 中期業績）：營收 3.16 億元（+106.6%）、期內虧損 1.08 億元、經調整虧損 6,401.3 萬元、毛利 1.50 億元、毛利率 47.4%、研發 1.02 億元、銷售及經銷開支 1.30 億元（費用率 41.0%）、匯兌損失增加約 6,610 萬元、上市開支 233 萬元；六軸 1.97 億元（+110.4%，占 62.2%）、四軸 4,160 萬元（+5.1%）、複合 2,749 萬元（+89.7%）、具身智能 4,522.9 萬元（上年同期 210.8 萬元） https://finance.sina.cn/2026-08-28/detail-inipwhrr9069212.d.html"
GLH = "格隆匯 2026-08-31 轉載中信建投證券點評：2026–2028 年營收預測 7.62／11.31／16.07 億元、歸母淨利 −1.40／−0.62／0.84 億元 https://m.gelonghui.com/news/5302694"
HUX = "虎嗅 2026-09-03（引創業板招股書與問詢回覆）：六軸協作機器人均價 2023 年 5.66 萬元／台、2025 年 3.82 萬元／台；2025 年全球協作機器人銷量份額 13.2%（灼識諮詢）；2026-06-30 現金及現金等價物 6.18 億元、銀行借款 1 億元；2026 年全年預計研發費用超 2 億元、銷售費用超 2 億元；招股書預計 2028 年營收 17.23 億元、具身智能收入超 5 億元、毛利率 40%–45%、期間費用率 35%–40%；具身智能在手訂單及框架協議超 6,000 萬元 https://www.huxiu.com/article/4888318.html"
BJN = "新京報 2026-07（引公司預估）：協作機器人在手訂單超 1 億元；具身智能在手訂單（含框架性意向協議）超 6,000 萬元 https://m.bjnews.com.cn/detail/1784115131129013.html"
PAPER = "澎湃新聞 2026-03-31：A 股發行不超過 4,888.39 萬股、募資淨額約 12 億元；2025 年兩次配售 https://www.thepaper.cn/newsDetail_forward_32864242"
BJB = "北京商報（同花順轉載）2026-09-22：創業板過會兩個月仍未提交註冊；上市委追問 2028 年扭虧預測的謹慎性 https://news.10jqka.com.cn/20260922/c680142112.shtml"
ETN = "經濟通公告列表（2026-11-29 讀取）：2026-08-24 中期業績公告、2026-09-30 中期報告；2026-07 至 11 月多次「根據 H 股股份激勵計劃於場內購買股份」 https://www.etnet.com.hk/www/tc/stocks/realtime/quote_announcement.php?code=2432"
CSV = "Yahoo Finance 日線（git 0c5eb39a 的 physical_ai/map/data/prices.csv；匯率見 markets/prices/closes_frozen_20261219.csv）"
LINE_I = "physical_ai/lines/industrial_robot/dist/20261116_工業機器人單位經濟_v0.1.xlsx"
LINE_H = "physical_ai/lines/humanoid/dist/20261116_人形機器人單位經濟_v0.1.xlsx"
def _cur(folder):
    """同業個股模型的現行成品（dist 頂層最新的 xlsx；對方改版、舊檔移走後不必再改這裡）。"""
    c = [p for p in glob.glob(os.path.join(ROOT, "physical_ai", folder, "dist", "*.xlsx")) if not os.path.basename(p).startswith("~$")]
    if not c: raise FileNotFoundError(f"physical_ai/{folder}/dist 沒有成品")
    return os.path.relpath(max(c, key=lambda p: (os.path.basename(p)[:8], os.path.basename(p))), ROOT).replace(os.sep, "/")
UBT = _cur("ubtech")
TCM = _cur("techman")
EST = _cur("estun")
RBR = _cur("rainbow_robotics")
GEK = _cur("geekplus")
DSR = _cur("doosan_robotics")
CO = "發行公司（立場：自家業績與前景；招股書另有發行定價誘因）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方，賣方有承銷與交易誘因）"
SELL = "賣方券商（立場：承銷與交易誘因；單一券商，非共識）"
MED = "媒體轉述公司招股書或公告（立場：公司說法；轉述未回原文核對）"


# ---------------- 線模型與同業模型讀值（建置時依代號取數；值抄入對帳頁）----------------
def _load_line():
    wi = openpyxl.load_workbook(os.path.join(ROOT, LINE_I), data_only=True)
    ws = wi["下游取數"]
    iid = {ws.cell(r, 1).value: r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str)}
    rows = []   # (代號, 名稱, 低, 基準, 高, 單位, 來源檔, 儲存格, 用途)
    r = iid["IR.inst.cobot.2025.base"]
    rows.append(("IR.inst.cobot.2025", "全球協作機器人裝機 2025（實績）", None, ws.cell(r, 5).value, None, "台", LINE_I, f"下游取數!E{r}", "cobot"))
    for y in range(2026, 2033):
        rl, rb, rh = (iid[f"IR.inst.cobot.{y}.{t}"] for t in ("lo", "base", "hi"))
        rows.append((f"IR.inst.cobot.{y}", f"全球協作機器人裝機 {y}", ws.cell(rl, 5).value, ws.cell(rb, 5).value, ws.cell(rh, 5).value, "台", LINE_I, f"下游取數!E{rl}／E{rb}／E{rh}", "cobot"))
    r = iid["IR.payback.cncobot"]
    rows.append(("IR.payback.cncobot", "國產協作回本期（中國一般工業）", None, ws.cell(r, 5).value, None, "年", LINE_I, f"下游取數!E{r}", "ref"))
    r = iid["IR.share.china_domestic.2025"]
    rows.append(("IR.share.china_domestic.2025", "中國裝機國產品牌占比 2025", None, ws.cell(r, 5).value, None, "%", LINE_I, f"下游取數!E{r}", "ref"))
    wn = wi["輸入"]
    r = next(r for r in range(1, wn.max_row + 1) if wn.cell(r, 1).value == "BODY_COBOT")
    rows.append(("BODY_COBOT", "國產協作本體價（線模型輸入頁，非下游取數）", wn.cell(r, 4).value, wn.cell(r, 5).value, wn.cell(r, 6).value, "元/台", LINE_I, f"輸入!D{r}:F{r}", "ref"))
    wh = openpyxl.load_workbook(os.path.join(ROOT, LINE_H), data_only=True)["下游取數"]
    hid = {wh.cell(r, 1).value: r for r in range(1, wh.max_row + 1) if isinstance(wh.cell(r, 1).value, str)}
    for y in range(2026, 2033):
        r = hid[f"SHIP_{y}"]
        rows.append((f"SHIP_{y}", f"全球人形出貨 {y}", wh.cell(r, 3).value, wh.cell(r, 4).value, wh.cell(r, 5).value, "台/年", LINE_H, f"下游取數!C{r}:E{r}", "ship"))
    r = hid["HUM_PRICE_2026"]
    rows.append(("HUM_PRICE_2026", "全尺寸售價 2026（出廠）", None, wh.cell(r, 4).value, None, "USD/台", LINE_H, f"下游取數!D{r}", "price"))
    for y in (2028, 2030, 2035):
        r = hid[f"HUM_PRICE_{y}"]
        rows.append((f"HUM_PRICE_{y}", f"全尺寸售價 {y}", wh.cell(r, 3).value, wh.cell(r, 4).value, wh.cell(r, 5).value, "USD/台", LINE_H, f"下游取數!C{r}:E{r}", "price"))
    return rows


def _peer_rev27(path, colhdr="FY2027"):
    """同業個股模型：PL 頁情境 B 的 FY2027 合併營收（回傳值與儲存格）。"""
    ws = openpyxl.load_workbook(os.path.join(ROOT, path), data_only=True)["PL"]
    start = next(r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.startswith("情境 B"))
    hr = next(r for r in range(start, start + 4) if any(str(ws.cell(r, c).value or "").startswith(colhdr) for c in range(2, 14)))
    c = next(c for c in range(2, 14) if str(ws.cell(hr, c).value or "").startswith(colhdr))
    rr = next(r for r in range(start, ws.max_row + 1) if ws.cell(r, 1).value == "營收（合併）")
    return ws.cell(rr, c).value, f"PL!{ws.cell(rr, c).coordinate}"


def _peer_in(path, keys):
    ws = openpyxl.load_workbook(os.path.join(ROOT, path), data_only=True)["In"]
    d = {ws.cell(r, 1).value: (ws.cell(r, 5).value, r) for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str)}
    return {k: d[k] for k in keys}


LINE_ROWS = _load_line()
UBT_REV27, UBT_CELL = _peer_rev27(UBT)
TCM_REV27, TCM_CELL = _peer_rev27(TCM)
EST_REV27, EST_CELL = _peer_rev27(EST)
RBR_REV27, RBR_CELL = _peer_rev27(RBR)
GEK_REV27, GEK_CELL = _peer_rev27(GEK)
DSR_REV27, DSR_CELL = _peer_rev27(DSR)
PU = _peer_in(UBT, ("sh_v", "cash_v", "fvtpl_v", "debt_v", "mi_v"))
PT = _peer_in(TCM, ("sh_v", "fin_v", "debt_v"))
PE = _peer_in(EST, ("sh_v", "cash_v", "invs_v", "debt_v", "dlike_v", "nci_v"))
PRB = _peer_in(RBR, ("sh_v", "cash_v", "sti_v", "debt_v"))
PD = _peer_in(DSR, ("sh_v", "cash_v", "sti_v", "invs_v", "debt_v", "mi_v"))
PG = _peer_in(GEK, ("sh_v", "cash_v", "debt_v"))
def _pc(d, k, path): return f"{path} In!E{d[k][1]}"

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

sec("A. 命題模組一：六軸協作機器人＝全球協作機器人裝機（線模型）× 越疆占比 × 平均售價")
inp("six_asp25", "六軸協作機器人平均售價 FY2025（萬元／台）", "萬元／台", None, 3.82, None, "Interested-party", HUX,
    "2023 年 5.66 萬元，兩年下跌 32.5%（年均約 −18%）。用來把營收換算成台數；招股書原文未回查", MED)
inp("six_pg26", "六軸平均售價年變化 FY2026", "%", -0.18, -0.10, 0.0, "Assumed", "2023→2025 年均約 −18%（" + "虎嗅 2026-09-03 引招股書）；2026 年售價未找到", "低＝延續過去兩年跌幅；高＝持平")
for s, v, lo, hi, note in (("A", 0.55, None, None, "樂觀：下半年維持高成長（上半年 +110.4%）"),
                           ("B", 0.35, 0.20, 0.55, "基準：下半年年增明顯低於上半年的 +110.4%（基期較高：2025 下半年占全年約七成）；協作機器人在手訂單超 1 億元（公司說法）"),
                           ("C", 0.20, None, None, "保守：價格競爭與海外需求放緩")):
    inp(f"six_h2g_{s}", f"情境 {s}：六軸協作機器人營收 2026 下半年年增", "%", lo, v, hi, "Assumed", note,
        "2025 下半年六軸營收＝全年 − 上半年（Derived，見 Hist 頁）；賣方共識 FY2026 營收 793 百萬元隱含下半年合併營收年增約 41%" if s == "B" else "區間見情境 A／B／C 三列")
for s, v, lo, hi, note in (("A", 0.08, None, None, "樂觀：海外通路與大客戶放量，占比再升 8 個百分點"),
                           ("B", 0.05, 0.01, 0.08, "基準：FY2026 隱含占比比 FY2025 高約 6 個百分點（Derived）；FY2027 再升 5 個百分點"),
                           ("C", 0.01, None, None, "保守：節卡、遨博等同業價格競爭，占比幾乎不動")):
    inp(f"six_d27_{s}", f"情境 {s}：六軸占線模型全球協作裝機比的變化 FY2027（百分點）", "pt", lo, v, hi, "Assumed", note,
        "占比＝本公司六軸銷量 ÷ 線模型全球協作裝機（IFR 口徑）；本公司六軸含小負載與桌面機型，與 IFR 口徑不完全一致，是口徑比、不是市占率" if s == "B" else "區間見情境 A／B／C 三列")
for s, v, lo, hi in (("A", 0.02, None, None), ("B", 0.015, -0.005, 0.02), ("C", -0.005, None, None)):
    inp(f"six_dl_{s}", f"情境 {s}：六軸占比每年變化 FY2028 起（百分點）", "pt/年", lo, v, hi, "Assumed",
        "無公開份額時序；公司稱 2025 年全球銷量份額 13.2%（灼識諮詢，招股書委託）", "基準 FY2032 占比約三成（線模型口徑）；低＝情境 C、高＝情境 A")
for s, v, lo, hi in (("A", -0.05, None, None), ("B", -0.08, -0.12, -0.05), ("C", -0.12, None, None)):
    inp(f"six_pg_{s}", f"情境 {s}：六軸平均售價年變化 FY2027 起", "%/年", lo, v, hi, "Assumed",
        "2023→2025 年均約 −18%；線模型國產協作本體價基準 8 萬元（區間 2–15 萬元）", "規模與零組件國產化使跌幅收斂；保守情境延續價格戰")

sec("B. 命題模組二：具身智能機器人＝FY2026 營收 × 全球人形出貨倍數（線模型）× 售價指數（線模型）× 相對份額")
for s, v, lo, hi, note in (("A", 90.0, None, None, "樂觀：框架協議轉為交付，下半年為上半年的兩倍"),
                           ("B", 60.0, 40.0, 90.0, "基準：上半年 45.2 百萬元；2026-06-30 在手訂單及框架協議超 6,000 萬元（公司說法）"),
                           ("C", 40.0, None, None, "保守：下半年低於上半年")):
    inp(f"emb_h2_{s}", f"情境 {s}：具身智能機器人營收 2026 下半年", "百萬元", lo, v, hi, "Assumed", note,
        "具身智能機器人銷量與單價公司未揭露（未找到）" if s == "B" else "區間見情境 A／B／C 三列")
for s, v, lo, hi, note in (("A", 1.3, None, None, "樂觀：相對 FY2026 的份額再升三成"),
                           ("B", 1.0, 0.6, 1.3, "基準：份額與 FY2026 持平，營收隨全球人形出貨金額成長"),
                           ("C", 0.6, None, None, "保守：頭部整機廠擴產，份額下滑四成")):
    inp(f"emb_rs27_{s}", f"情境 {s}：具身智能相對份額 FY2027（FY2026＝1）", "x", lo, v, hi, "Assumed", note,
        "相對份額＝本公司具身營收 ÷（全球人形出貨 × 售價指數），以 FY2026 為 1；絕對份額需要單價，公司未揭露" if s == "B" else "區間見情境 A／B／C 三列")
for s, v, lo, hi in (("A", 0.0, None, None), ("B", -0.12, -0.25, 0.0), ("C", -0.25, None, None)):
    inp(f"emb_rsg_{s}", f"情境 {s}：具身智能相對份額年變化 FY2028 起", "%/年", lo, v, hi, "Assumed",
        "無公開依據；線模型全球人形出貨 2026→2030 基準成長約 9 倍，新進者多", "基準假設份額逐年被稀釋；公司招股書預計 2028 年具身收入超 5 億元（有利害關係方，不採用，列 Recon）")

sec("C. 其他產品：四軸協作機器人、複合機器人、其他")
inp("four_h2g", "四軸協作機器人營收 2026 下半年年增", "%", -0.05, 0.03, 0.10, "Assumed", "上半年 +5.1%；FY2025 −3.0%", "教育與桌面市場成熟")
inp("four_g", "四軸協作機器人營收年增 FY2027 起", "%/年", -0.05, 0.0, 0.05, "Assumed", "FY2025 −3.0%、2026 上半年 +5.1%（Derived）", "")
inp("cmp_h2g", "複合機器人營收 2026 下半年年增", "%", 0.10, 0.30, 0.50, "Assumed", "上半年 +89.7%；FY2025 +27.3%", "下半年基期較高（2025 下半年占全年約八成）")
for s, v, lo, hi in (("A", 0.35, None, None), ("B", 0.20, 0.05, 0.35), ("C", 0.05, None, None)):
    inp(f"cmp_g27_{s}", f"情境 {s}：複合機器人營收年增 FY2027", "%", lo, v, hi, "Assumed", "FY2025 +27.3%；無公司指引", "線模型無對應變數（自設）")
for s, v, lo, hi in (("A", 0.20, None, None), ("B", 0.12, 0.03, 0.20), ("C", 0.03, None, None)):
    inp(f"cmp_gl_{s}", f"情境 {s}：複合機器人營收年增 FY2028 起", "%/年", lo, v, hi, "Assumed", "無公司指引", "線模型無對應變數（自設）")
inp("oth_h2", "其他營收 2026 下半年", "百萬元", 3.0, 5.0, 8.0, "Assumed", "上半年約 5.0 百萬元（殘差；Derived）；FY2025 9.4", "")
inp("oth_g", "其他營收年增 FY2027 起", "%/年", 0.0, 0.03, 0.06, "Assumed", "無公司指引", "")

sec("D. 毛利率、營業費用與損益表下半段")
inp("gm_fy26", "合併毛利率 FY2026", "%", 0.455, 0.47, 0.48, "Derived", "2026 上半年 47.4%（剔除存貨減值 48.9%）；2025 下半年 45.6%、FY2025 46.1%（" + SA_H + "）", "下半年具身智能占比上升，毛利率略低於上半年")
for s, v, lo, hi in (("A", 0.46, None, None), ("B", 0.43, 0.39, 0.46), ("C", 0.39, None, None)):
    inp(f"gm_lt_{s}", f"情境 {s}：合併毛利率 FY2030 起（FY2027–FY2030 由 FY2026 線性收斂）", "%", lo, v, hi, "Assumed",
        "公司招股書自己的毛利率目標 40%–45%（對公司不利的揭露，可信度高於有利目標；個股模型原則第 10 節第 17 條）；歷史 43.5%–47.4%", "基準取公司區間中段；情境 C 低於公司區間（價格戰），情境 A 略高於上緣")
inp("opex_fy26", "銷售、行政與研發費用合計 FY2026", "百萬元", 575.0, 600.0, 630.0, "Derived",
    "上半年 285.0（銷售及行政 183.39＋研發 101.6；" + SA_H + "）；公司預計全年研發超 2 億元、銷售超 2 億元（" + "虎嗅 2026-09-03）", "下半年約 315：銷售約 150（2025 下半年為上半年的 1.22 倍）、研發約 110、行政約 55；含股份支付（上半年約 42，Derived）")
for s, v, lo, hi in (("A", 0.04, None, None), ("B", 0.02, 0.0, 0.08), ("C", 0.0, None, None)):
    inp(f"gop_{s}", f"情境 {s}：固定費用年增 FY2027 起（銷售、行政與研發）", "%/年", lo, v, hi, "Assumed",
        "歷史：FY2024 +19%、FY2025 +24%、FY2026 估 +62%（Derived）；公司招股書期間費用率目標 35%–40%（2028 年）", "基準假設費用增速大幅放緩（扭虧的必要條件）；高案 8% 仍低於歷史")
inp("vopx", "變動費用 ÷ 營收增量（FY2027 起）", "%", 0.08, 0.15, 0.30, "Assumed", "歷史增量費用 ÷ 增量營收：FY2024 55%、FY2025 60%、FY2026 估約 78%（Derived）", "基準遠低於歷史，反映公司扭虧計畫；高案 30%")
inp("ooi_fy26", "其他經營收益 FY2026（政府補助、增值稅退稅等；不含利息、公允價值與投資收益）", "百萬元", 50.0, "=101.113-43.207-7.302-22.414+35", 80.0, "Derived",
    "公司 2026 年中期報告（港交所披露易，2026-06-30）：上半年其他收入 101.113，扣公允價值收益 43.207、投資收益 7.302、利息收入 22.414，經常性為 28.19；下半年假設 35", "前版把公允價值與投資收益當成經常性，估 110；這兩項改列業外")
inp("ooi_r", "其他經營收益 ÷ 營收（FY2027 起）", "%", 0.06, 0.09, 0.11, "Derived", "歷史（銷售、行政與研發 − 資料商營業費用淨額）÷ 營收：FY2023 10.3%、FY2024 9.7%、FY2025 10.2%（Derived；" + SA_IS + "）",
      "增值稅退稅隨營收、政府補助不一定隨營收；基準略低於歷史")
inp("nonop_fy26", "業外淨額 FY2026（利息、公允價值與投資收益 − 匯兌損失 − 財務成本等）", "百萬元", 10.5, "=-20+43.207+7.302", 40.5, "Assumed",
    "上半年匯兌損失 66.14（" + SA_H + "）；利息收入全年估約 50（定期存款與現金約 20 億元）；其他與財務成本約 −6；上半年公允價值收益 43.2 與投資收益 7.3 由其他經營收益移入", "下半年匯兌與公允價值不預測（基準 0）；不進 FCFF")
inp("nonop", "業外淨額 FY2027 起（利息收入為主；不預測匯兌）", "百萬元", 25.0, 40.0, 55.0, "Assumed", "淨現金約 17–18 億元 × 約 2.3%，隨現金消耗下降", "不進 FCFF")
inp("tax_fy26", "所得稅 FY2026（正值＝費用）", "百萬元", None, 3.0, None, "Assumed", "上半年 2.87（" + SA_H + "）", "金額小，不設區間")
inp("mi_fy26", "少數股東損益 FY2026（負值＝少數股東分擔虧損）", "百萬元", None, -3.5, None, "Assumed", "上半年 −2.21（期內虧損 107.94 與母公司應佔 105.72 之差；Derived）", "FY2027 起設 0（金額小）")
inp("tax_w", "有效稅率（只對正的稅前利益；累計虧損抵減未建模）", "%", None, 0.15, 0.25, "Analogy", "類比：中國高新技術企業所得稅率 15%；一般稅率 25% 作高案", "累計虧損（2025 年底未分配利潤 −3.45 億元）可抵減未來稅負，未建模（偏保守）")
inp("div_r", "股利 ÷ 淨利", "%", None, 0.0, None, "Assumed", "虧損公司，未派息", "只用於收支關卡")

sec("E. 現金流")
inp("da_fy26", "折舊攤銷 FY2026", "百萬元", None, 36.0, None, "Assumed", "FY2025 33.09、FY2024 32.34（" + SA_CF + "；含使用權資產折舊）", "")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2027 起）", "%", 0.035, 0.045, 0.065, "Derived", "FY2025 6.7%、FY2024 8.7%（Derived）；營收放大後比率下降", "")
inp("capex_fy26", "資本支出 FY2026", "百萬元", 60.0, 100.0, 140.0, "Assumed", "FY2025 14.44；2026-06-30 物業廠房設備較年初增加 81（含使用權資產約 33；" + SA_BS + "）；賣方共識 FY2026 自由現金流 −513（" + "stockanalysis.com forecast 頁）", "上半年現金與定存合計減少約 433，去向明細未取得")
inp("fc_cx", "資本支出 ÷ 營收（FY2027 起）", "%", 0.025, 0.04, 0.06, "Assumed", "FY2023–FY2025 約 3%–4%；A 股募投項目（多足與人形）若執行會更高", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.20, 0.30, 0.45, "Derived",
    "FY2025：（應收＋存貨 − 應付）由 192.97 增至 225.88，增 32.91 ÷ 營收增量 118.53 ＝ 28%；FY2024 25%（" + SA_BS + "）", "2026-06-30 存貨升至 329.54（較年初 +133）")

sec("F. 估值輸入（評價日 2026-12-31；資產負債表 2026-06-30）")
inp("px", "股價（2026-12-18 收盤，港元）", "HK$", None, 18.67, None, "Verified", CSV + "：2432.HK 2026-12-18 收盤 18.67", "")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,12,18)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("fx_hkd", "港元兌美元（HKD=X，2026-12-18）", "HKD/USD", None, 7.8342, None, "Verified", CSV + "：HKD=X 2026-12-18 7.8342", "")
inp("fx_cny", "人民幣兌美元（CNY=X，2026-12-18）", "CNY/USD", None, 6.7052, None, "Verified", CSV + "：CNY=X 2026-12-18 6.7052", "")
inp("fx_twd", "新台幣兌美元（TWD=X，2026-12-18）", "TWD/USD", None, 33.0989, None, "Verified", CSV + "：TWD=X 2026-12-18 33.0989", "同業換算用")
inp("fx_krw", "韓元兌美元（KRW=X，2026-12-18）", "KRW/USD", None, 1338.800049, None, "Verified", CSV + "：KRW=X 2026-12-18 1,338.80", "同業換算用")
inp("fx_hc", "港元 ÷ 人民幣", "HKD/CNY", None, "=fx_hkd/fx_cny", None, "Derived", "＝HKD=X ÷ CNY=X", "人民幣每股價值 × 本值 ＝ 港元")
inp("sh_v", "評價日股數（已發行股份：H 股 393.798547＋內資股 46.156853）", "百萬股", None, 439.9554, None, "Verified", AR + "：2025-12-31 已發行 439,955,400 股",
    "資料商 2026-06-30 流通股 439.74。購股權：2025-10 授出 0.61 百萬份、2026-02 授出 8.64 百萬份（行使價 37.78 港元，高於現價，庫藏股法淨股數為 0）；股份獎勵 1.53 百萬份由受託人場內購股支應，不另加")
inp("cash_v", "現金及現金等價物（2026-06-30）", "百萬元", None, 618.31, None, "Verified", SA_BS + "；" + "虎嗅 2026-09-03：6.18 億元", "")
inp("sti_v", "短期投資（定期存款等；2026-06-30）", "百萬元", None, 1374.0, None, "Verified", SA_BS + "：Short-Term Investments 1,374（2025-12-31 定期存款 1,844.81）", "")
inp("oth_fin", "其他金融資產：結構性存款 100.687＋股權投資 44.916＋聯營公司 12.231（2026-06-30）", "百萬元", 0.0, "=100.687+44.916+12.231", None, "Verified",
    "公司 2026 年中期報告（港交所披露易，2026-06-30）：按公平值計入損益的結構性存款與股權投資、聯營公司權益", "DCF 標準規格第 3a 節：非營業投資以帳面值計入；外匯合約 7.4 不計。低案 0")
inp("debt_v", "有息負債（2026-06-30；銀行借款約 100.65＋租賃負債 41.49）", "百萬元", None, 142.14, None, "Verified", SA_BS + "：Total Debt 142.14；" + "虎嗅 2026-09-03：銀行借款 1 億元", "")
inp("ash_on", "尾端：A 股發行完成開關（0＝未發行；1＝發行 48.88 百萬股、募資 1,200 百萬元）", "開關", None, 0, 1, "Assumed",
    "創業板 2026-07-22 過會，至資料截止日未提交註冊（" + "北京商報 2026-09-22）", "事件型尾端只進 Sens、不進基準（第 10 節第 19 條；未來新股不進 DCF 每股價值）")
inp("ash_sh", "A 股發行股數上限", "百萬股", None, 48.883933, None, "Verified", AR + "：建議 A 股發行不超過 48,883,933 股", "只在開關＝1 時使用")
inp("ash_cash", "A 股募資額", "百萬元", None, 1200.0, None, "Interested-party", PAPER, "只在開關＝1 時使用；按上限股數換算每股約 24.5 元，高於 H 股現價", CO)
inp("stub_frac", "Stub 期（2026-06-30 → 評價日 2026-12-31）", "年", None, "=(DATE(2026,12,31)-DATE(2026,6,30))/365", None, "Derived", "＝(評價日 − 資產負債表日) ÷ 365", "Stub FCFF＝FY2026 FCFF × stub_frac（粗估）")
inp("rf", "無風險利率（中國 10 年期國債）", "%", None, 0.0161, None, "Verified", "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（與 " + UBT + " 等本專案中國個股模型同一取值，跨模型一致；本輪未重查）", "逾期：取值日 2026-11-05，與股價基準日相差超過 2 個交易日")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "中國國家風險溢酬", "%", None, 0.0091, None, "Verified", "Damodaran Country Risk Premium 表（2026-01 更新）：China 0.91%（沿用 " + UBT + " In 頁取值；本輪未重查）", "")
inp("beta", "β", "x", 1.2, 1.5, 2.0, "Assumed", SA_ST + "：5 年 β 無值（2024-12 上市，未滿 3 年）", "以高成長虧損型硬體股 1.5 為基準（與優必選模型同值），區間 1.2–2.0；兩來源 Blume 調整無法執行")
inp("kd", "稅前負債成本", "%", None, "=rf+0.02", None, "Assumed", "rf ＋ 2pt；FY2025 融資成本 3.0 ÷ 平均借款約 1.5 億元 ≈ 2%", "負債占比小，對 WACC 幾無影響")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC；高案 +5pt", "")
inp("tv_alt", "終值替代法開關（0＝標準法；1＝終值改用 FCFF(FY2032) ×(1＋g) ÷ (WACC − g)）", "開關", None, 0, 1, "Assumed", "DCF 標準規格第 4 節：敏感度須含終值替代法", "基準 0；高＝1 只用於 Sens")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "敏感度用開關，基準 0", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("dps_tgt", "評價日到目標時點之每股股利（港元）", "HK$", None, 0.0, None, "Assumed", "未派息", "")
inp("w_dcf", "DCF 權重（其餘為同業 EV／營收法）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺越疆對同業的歷史相對倍數；上市未滿兩年）", "第 10 節第 18、47 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("G. 同業 EV／營收（FY2027；股價 2026-12-18 收盤；分母用本專案同業個股模型情境 B 的 FY2027 營收；Comparable 用）")
inp("pxp_9880", "股價：優必選 UBTech 9880.HK（人形整機）", "HK$", None, 79.0, None, "Verified", CSV + "：9880.HK 2026-12-18 收盤", "")
inp("sh_9880", "股數：優必選", "百萬股", None, PU["sh_v"][0], None, "Verified", _pc(PU, "sh_v", UBT), "港交所 2026 中期業績公告（該模型出處）")
inp("nc_9880", "淨現金扣少數股東權益：優必選（十億元人民幣）", "十億元", None, f"={PU['cash_v'][0]}+{PU['fvtpl_v'][0]}-{PU['debt_v'][0]}-{PU['mi_v'][0]}", None, "Derived", UBT + " In 頁 cash_v＋fvtpl_v − debt_v − mi_v（2026-06-30）", "")
inp("rv_9880", "FY2027 營收：優必選（本專案模型情境 B；十億元人民幣）", "十億元", None, UBT_REV27, None, "Derived", UBT + " " + UBT_CELL + "；該模型 README「營收分部」表", "第四批補充第 4 點：同業已有本專案模型者，分母用該模型同口徑數字")
inp("evs_9880", "EV／營收 FY2027：優必選", "x", None, "=(pxp_9880*sh_9880/1000/fx_hc-nc_9880)/rv_9880", None, "Derived", "＝(港元市值 ÷ 港元／人民幣 − 淨現金) ÷ 營收", "")
inp("pxp_4585", "股價：達明機器人 Techman 4585.TW（協作機器人）", "NT$", None, 256.0, None, "Verified", CSV + "：4585.TW 2026-12-18 收盤", "")
inp("sh_4585", "股數：達明（稀釋）", "百萬股", None, PT["sh_v"][0], None, "Derived", _pc(PT, "sh_v", TCM), "")
inp("nc_4585", "金融資產 − 借款：達明（百萬元新台幣）", "NT$M", None, f"={PT['fin_v'][0]}-{PT['debt_v'][0]}", None, "Derived", TCM + " In 頁 fin_v − debt_v（2026-09-30）", "")
inp("rv_4585", "FY2027 營收：達明（本專案模型情境 B；百萬元新台幣）", "NT$M", None, TCM_REV27, None, "Derived", TCM + " " + TCM_CELL, "同口徑")
inp("evs_4585", "EV／營收 FY2027：達明", "x", None, "=(pxp_4585*sh_4585-nc_4585)/rv_4585", None, "Derived", "＝(市值 − 金融資產＋借款) ÷ 營收", "")
inp("pxp_002747", "股價：埃斯頓 Estun 002747.SZ（工業機器人整機）", "元", None, 27.389999, None, "Verified", CSV + "：002747.SZ 2026-12-18 收盤", "")
inp("sh_002747", "股數：埃斯頓（A＋H 總股本）", "百萬股", None, PE["sh_v"][0], None, "Derived", _pc(PE, "sh_v", EST), "")
inp("nd_002747", "淨負債＋類債務＋少數股東權益：埃斯頓（百萬元；2026-09-30）", "百萬元", None, f"={PE['debt_v'][0]}+{PE['dlike_v'][0]}-{PE['cash_v'][0]}-{PE['invs_v'][0]}+{PE['nci_v'][0]}", None, "Derived", EST + " In 頁 debt_v＋dlike_v − cash_v − invs_v＋nci_v（公司第三季報告原文）", "")
inp("rv_002747", "FY2027 營收：埃斯頓（本專案模型情境 B；百萬元）", "百萬元", None, EST_REV27, None, "Derived", EST + " " + EST_CELL, "同口徑")
inp("evs_002747", "EV／營收 FY2027：埃斯頓", "x", None, "=(pxp_002747*sh_002747+nd_002747)/rv_002747", None, "Derived", "＝(市值＋淨負債＋少數股東權益) ÷ 營收", "")
inp("pxp_454910", "股價：斗山機器人 Doosan Robotics 454910.KS（協作機器人）", "₩", None, 56100.0, None, "Verified", CSV + "：454910.KS 2026-12-18 收盤", "")
inp("sh_454910", "股數：斗山機器人", "百萬股", None, PD["sh_v"][0], None, "Verified", _pc(PD, "sh_v", DSR), "")
inp("nc_454910", "淨現金：斗山機器人（十億韓元）", "₩B", None, f"={PD['cash_v'][0]}+{PD['sti_v'][0]}+{PD['invs_v'][0]}-{PD['debt_v'][0]}-{PD['mi_v'][0]}", None, "Derived", DSR + " In 頁 cash_v＋sti_v＋invs_v − debt_v − mi_v（2026-09-30）", "")
inp("rv_454910", "FY2027 營收：斗山機器人（本專案模型情境 B；十億韓元）", "₩B", None, DSR_REV27, None, "Derived", DSR + " " + DSR_CELL, "同口徑")
inp("evs_454910", "EV／營收 FY2027：斗山機器人", "x", None, "=(pxp_454910*sh_454910/1000-nc_454910)/rv_454910", None, "Derived", "＝(股價 × 股數 − 淨現金) ÷ 營收", "")
inp("pxp_277810", "股價：Rainbow Robotics 277810.KQ（協作與移動型人形）", "₩", None, 527000.0, None, "Verified", CSV + "：277810.KQ 2026-12-18 收盤", "")
inp("sh_277810", "股數：Rainbow Robotics", "百萬股", None, PRB["sh_v"][0], None, "Derived", _pc(PRB, "sh_v", RBR), "")
inp("nc_277810", "淨現金：Rainbow Robotics（十億韓元）", "₩B", None, f"={PRB['cash_v'][0]}+{PRB['sti_v'][0]}-{PRB['debt_v'][0]}", None, "Derived", RBR + " In 頁 cash_v＋sti_v − debt_v（2026-06-30）", "")
inp("rv_277810", "FY2027 營收：Rainbow Robotics（本專案模型情境 B；十億韓元）", "₩B", None, RBR_REV27, None, "Derived", RBR + " " + RBR_CELL, "同口徑")
inp("evs_277810", "EV／營收 FY2027：Rainbow Robotics", "x", None, "=(pxp_277810*sh_277810/1000-nc_277810)/rv_277810", None, "Derived", "＝(股價 × 股數 − 淨現金) ÷ 營收", "韓國掛牌機器人股倍數遠高於其他市場")
inp("ms_all", "同業 5 家 EV／營收中位數（進 Comparable）", "x", None, "=MEDIAN(evs_9880,evs_4585,evs_002747,evs_454910,evs_277810)", None, "Derived", "少於 8 家，不做迴歸（第 10 節第 7 條）；韓國兩家與其他三家差距達數倍到數十倍",
    "宇樹（688836）報價不在收盤檔：報價日未取得，未納入；節卡、遨博未上市")
inp("ms_xkr", "不含韓國的同業 3 家中位數（優必選、達明、埃斯頓；只作對照，不進模型）", "x", None, "=MEDIAN(evs_9880,evs_4585,evs_002747)", None, "Derived", "＝三家倍數的中位數", "另作 Sens 案例")
inp("ms_kr", "韓國同業 2 家平均（斗山機器人、Rainbow Robotics；只作對照，不進模型）", "x", None, "=AVERAGE(evs_454910,evs_277810)", None, "Derived", "＝兩家倍數的平均", "另作 Sens 案例")
inp("evs_2590", "EV／營收 FY2027：極智嘉 Geek+ 2590.HK（倉儲 AMR；只作對照，不進模型）", "x", None,
    f"=(6.02*{PG['sh_v'][0]}/fx_hc-({PG['cash_v'][0]}-{PG['debt_v'][0]}))/{GEK_REV27}", None, "Derived", GEK + " In 頁 sh_v、cash_v、debt_v 與 " + GEK_CELL + "；" + CSV + "：2590.HK 2026-12-18 收盤 6.02", "業務為倉儲移動機器人，與協作整機不同，未進中位數")
inp("cons_rev26", "賣方共識 FY2026 營收（只作對照，不進模型）", "百萬元", 739.0, 793.09, 863.0, "Interested-party", SA_FC + "：7 位分析師，低 739／平均 793.09／高 863", "中期業績（2026-08-24）後更新；只作對照，不進模型", DV)
inp("cons_rev27", "賣方共識 FY2027 營收（只作對照，不進模型）", "百萬元", None, 1080.0, None, "Interested-party", SA_FC + "：Revenue Next Year 1.08B", "只作對照，不進模型", DV)
inp("cons_ni26", "賣方共識 FY2026 淨利（只作對照，不進模型）", "百萬元", None, -128.21, None, "Interested-party", SA_FC, "只作對照，不進模型", DV)
inp("cons_op26", "賣方共識 FY2026 營業利益（只作對照，不進模型）", "百萬元", None, -110.93, None, "Interested-party", SA_FC, "只作對照，不進模型", DV)
inp("citic_rev27", "中信建投 FY2027 營收預測（只作對照，不進模型）", "百萬元", None, 1131.0, None, "Interested-party", GLH, "只作對照，不進模型", SELL)
inp("citic_rev28", "中信建投 FY2028 營收預測（只作對照，不進模型）", "百萬元", None, 1607.0, None, "Interested-party", GLH, "只作對照，不進模型", SELL)
inp("citic_ni28", "中信建投 FY2028 歸母淨利預測（只作對照，不進模型）", "百萬元", None, 84.0, None, "Interested-party", GLH, "只作對照，不進模型", SELL)
inp("co_rev28", "公司招股書預計 FY2028 營收（扭虧情形；只作對照，不進模型）", "百萬元", None, 1723.0, None, "Interested-party", HUX, "上市委曾追問謹慎性；只作對照，不進模型", CO)
inp("co_emb28", "公司招股書預計 FY2028 具身智能收入下限（只作對照，不進模型）", "百萬元", None, 500.0, None, "Interested-party", HUX, "只作對照，不進模型", CO)
inp("cons_tp", "賣方共識目標價（8 家平均；只作對照，不進模型）", "HK$", 40.17, 53.54, 70.27, "Interested-party", SA_FC + "：低 40.17／平均 53.54／高 70.27；更新 2026-08-26（當時股價約 21 港元）", "股價 2026-11-20 曾跌至 14.40，目標價多未更新；只作對照，不進模型", DV)
inp("emb_asp", "具身智能每台營收換算值（萬元／台；只作對照，不進模型）", "萬元／台", None, 15.0, None, "Assumed", "公司未揭露具身智能銷量與單價（未找到）；量級假設 8–25 萬元", "只用於 Recon 頁把營收換算成台數、對照線模型全球人形出貨；只作對照，不進模型")


def build(path, ov=None, sens=None, rev=None):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額百萬元人民幣、股數百萬股、EPS 人民幣元、股價與目標價港元"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未取得」或「未找到」"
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
            c = IN.cell(r, col, v)
            if col == 5: c.font = BLUE
        IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2); IN.cell(r, 10, inc)
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    LAST_IN = r - 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    for f, lab in FAM:
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}")
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 56; IN.column_dimensions["H"].width = 70

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（國際財務報告準則，合併；百萬元人民幣）。FY 為年度；H1'25、H1'26＝上半年；H2'25＝FY2025 − H1'25（Derived）。資產負債項目 H1'26 欄為 2026-06-30。公式只引用本頁儲存格（定義名稱 h_*）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "H1'25", "H2'25", "H1'26", "標記", "來源"])
    HK = ("fy23", "fy24", "fy25", "h125", "h225", "h126")
    D_E = "=D{r}-E{r}"
    HR = [  # (鍵, 標籤, FY23, FY24, FY25, H1'25, H2'25, H1'26, 標記, 來源)
        ("rev", "營收", 286.75, 373.678, 492.209, 153.09, D_E, 316.32, "Verified", AR + "（FY2024、FY2025）；FY2023 與半年度：" + SA_IS + "、" + SA_H),
        ("six", "六軸協作機器人 營收", None, 208.888, 302.168, "=G{r}/(1+1.104)", D_E, 197.0, "Verified", AR + "；H1'26 取自媒體「1.97 億元」（取到百萬元）、H1'25＝H1'26 ÷ (1＋110.4%)（Derived）：" + SINA),
        ("four", "四軸協作機器人 營收", None, 95.837, 92.951, "=G{r}/(1+0.051)", D_E, 41.6, "Verified", AR + "；H1'26 4,160 萬元、H1'25＝H1'26 ÷ (1＋5.1%)（Derived）；同上媒體"),
        ("cmp", "複合機器人 營收", None, 53.12, 67.61, "=G{r}/(1+0.897)", D_E, 27.49, "Verified", AR + "；H1'26 2,749 萬元、H1'25＝H1'26 ÷ (1＋89.7%)（Derived）；同上媒體"),
        ("emb", "具身智能機器人 營收", None, 3.863, 20.042, 2.108, D_E, 45.229, "Verified", AR + "；H1'26 4,522.9 萬元、H1'25 210.8 萬元；同上媒體"),
        ("ot", "其他 營收", None, 11.97, 9.438, "=E3-E4-E5-E6-E7", D_E, "=G3-G4-G5-G6-G7", "Verified", AR + "；半年度為殘差（Derived）"),
        ("cogs", "營業成本（銷售成本）", 161.91, 199.699, 265.499, 81.17, D_E, 166.49, "Verified", AR + "；" + SA_H),
        ("sga", "銷售及經銷開支＋行政開支", 180.45, "=138.033+88.823", "=182.317+73.184", 109.35, D_E, 183.39, "Verified", AR + "；FY2023 與半年度為資料商 SG&A（" + SA_H + "）"),
        ("rd", "研發開支", 70.53, 71.792, 114.652, 40.89, D_E, 101.6, "Verified", AR + "；" + SA_H),
        ("op", "營業利益（資料商口徑：毛利 − 銷售、行政、研發 − 減值 ＋ 其他經營收益；不含利息與匯兌）", -96.51, -88.54, -93.37, None, None, None, "Verified", SA_IS + "；半年度資料商把利息收入併入其他經營收益，口徑不同，不列"),
        ("pbt", "除稅前利益（虧損）", -89.8, -94.019, -84.186, -40.05, D_E, -105.07, "Verified", AR + "；" + SA_H),
        ("tax", "所得稅（正值＝費用）", 13.48, 1.344, -0.139, 0.82, D_E, 2.87, "Verified", AR + "；" + SA_H),
        ("ni", "母公司擁有人應佔淨利（虧損）", -103.28, -95.363, -83.535, -40.87, D_E, -105.72, "Verified", AR + "；" + SA_H),
        ("eps", "每股基本及攤薄盈利（人民幣元）", -0.29, -0.26, -0.20, None, None, -0.24, "Verified", AR + "；" + SA_IS),
        ("wsh", "加權平均股數（百萬股）", 360.0, 361.0, 415.0, None, None, 440.0, "Verified", SA_IS + "（資料商；公告原文未列於讀取段落）"),
        ("da", "折舊攤銷（現金流量表；含使用權資產）", 32.57, 32.34, 33.09, None, None, None, "Verified", SA_CF),
        ("cx", "資本支出", 11.31, 12.45, 14.44, None, None, None, "Verified", SA_CF + "；年度業績公告口徑約 15.2（FY2025）、14.6（FY2024）"),
        ("sbc", "以股份為基礎的付款", 21.46, 26.356, 34.447, 17.92, D_E, 41.6, "Verified", AR + "；" + SA_CF + "；H1'26＝期內虧損 107.94 − 經調整虧損 64.013 − 上市開支 2.33（Derived）"),
        ("ar", "應收款項（期末；資料商口徑）", 60.44, 96.14, 136.29, None, None, 118.14, "Verified", SA_BS),
        ("inv", "存貨（期末）", 141.52, 137.52, 196.37, None, None, 329.54, "Verified", SA_BS + "；" + AR),
        ("ap", "應付帳款（期末）", 30.91, 40.69, 106.78, None, None, 127.83, "Verified", SA_BS + "；" + AR),
        ("cash", "現金及現金等價物（期末）", 110.96, 883.76, 580.29, None, None, 618.31, "Verified", SA_BS + "；" + AR),
        ("sti", "定期存款等短期投資（期末）", 0.0, 0.0, 1844.81, None, None, 1374.0, "Verified", AR + "；" + SA_BS),
        ("debt", "有息負債（銀行借款＋租賃負債，期末）", 67.2, 226.47, 79.7, None, None, 142.14, "Verified", SA_BS),
        ("ocf", "營業現金流", -157.70, -91.68, -42.59, -64.92, D_E, None, "Verified", SA_CF + "；2026 年第一季 −131（" + "虎嗅 2026-09-03）"),
        ("ooiv", "資料商「其他營業費用」（負值＝其他經營收益；H1'26 含利息收入）", -33.57, -38.83, -53.45, -34.74, D_E, -101.11, "Verified", SA_IS + "；" + SA_H),
        ("fxl", "匯兌損益（負值＝損失）", 1.16, 0.2, -28.4, 0.37, None, -66.14, "Verified", SA_H + "；FY2025：年度業績公告「匯兌損失增加 28.4 百萬元」（近似）"),
    ]
    HROW = {k: 3 + i for i, (k, *_) in enumerate(HR)}
    assert [HROW[k] for k in ("rev", "six", "four", "cmp", "emb", "ot")] == [3, 4, 5, 6, 7, 8]
    DER = {"H2'25"}
    for i, row in enumerate(HR, 3):
        k, lab = row[0], row[1]
        H.cell(i, 1, lab)
        for j, v in enumerate(row[2:8]):
            if isinstance(v, str): v = v.format(r=i)
            c = H.cell(i, 2 + j, v if v is not None else "未取得")
            if v is not None and not (isinstance(v, str) and (j == 4 or k == "ot" or "/(1+" in v)): c.font = BLUE
            dn(f"h_{k}_{HK[j]}", f"Hist!${'BCDEFG'[j]}${i}")
        H.cell(i, 8, row[8]); H.cell(i, 9, row[9])
    i = 3 + len(HR)
    H.cell(i, 1, "毛利（Derived）"); [H.cell(i, 2 + j, f"={L}{HROW['rev']}-{L}{HROW['cogs']}") for j, L in enumerate("BCDEFG")]
    HROW["gp"] = i; i += 1
    H.cell(i, 1, "毛利率（Derived）"); [H.cell(i, 2 + j, f"={L}{HROW['gp']}/{L}{HROW['rev']}") for j, L in enumerate("BCDEFG")]
    for L in "BCDEFG": H[f"{L}{i}"].number_format = "0.0%"
    HROW["gm"] = i; i += 1
    H.cell(i, 1, "銷售、行政與研發費用合計（Derived）"); [H.cell(i, 2 + j, f"={L}{HROW['sga']}+{L}{HROW['rd']}") for j, L in enumerate("BCDEFG")]
    for j, L in enumerate("BCDEFG"): dn(f"h_opex_{HK[j]}", f"Hist!${L}${i}")
    HROW["opex"] = i; i += 1
    H.cell(i, 1, "費用合計 ÷ 營收（Derived）"); [H.cell(i, 2 + j, f"={L}{HROW['opex']}/{L}{HROW['rev']}") for j, L in enumerate("BCDEFG")]
    for L in "BCDEFG": H[f"{L}{i}"].number_format = "0.0%"
    i += 1
    H.cell(i, 1, "增量費用 ÷ 增量營收（Derived）")
    for L, p in (("C", "B"), ("D", "C")): H[f"{L}{i}"] = f"=({L}{HROW['opex']}-{p}{HROW['opex']})/({L}{HROW['rev']}-{p}{HROW['rev']})"; H[f"{L}{i}"].number_format = "0.0%"
    i += 1
    H.cell(i, 1, "檢查：產品別合計 − 營收（FY2024、FY2025、H1'25、H1'26；應為 0）")
    for L in "CDEG": H[f"{L}{i}"] = f"=ROUND(SUM({L}{HROW['six']}:{L}{HROW['ot']})-{L}{HROW['rev']},6)"
    HROW["chk"] = i; i += 1
    H.cell(i, 1, "營運資金（應收＋存貨 − 應付；Derived）")
    for L in "BCDG": H[f"{L}{i}"] = f"={L}{HROW['ar']}+{L}{HROW['inv']}-{L}{HROW['ap']}"
    HROW["wc"] = i; i += 1
    H.cell(i, 1, "六軸銷量 FY2025（台；＝營收 ÷ 平均售價；Derived）"); H[f"D{i}"] = f"=D{HROW['six']}/six_asp25*100"; H[f"D{i}"].number_format = "#,##0"; HROW["u6"] = i; i += 1
    H.cell(i + 1, 1, "FY2023 產品別營收：未取得（港股年度業績公告只列兩年；招股書口徑為中國會計準則，複合機器人占 17.05%，未採用）。H1'26、H1'25 的產品別金額取自媒體轉述中期業績（六軸取到百萬元），其他為殘差；中期報告的其他收入與金融資產明細已於 v0.2 補讀。"
           "半年度行政開支與長期存款：未取得。")
    H.column_dimensions["A"].width = 60; H.column_dimensions["I"].width = 60

    # ---------------- 對帳（線層級變數）----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型讀取的線層級變數（線 2a 工業機器人〔協作〕、線 2b 人形；值抄自線模型「下游取數」頁，標明來源檔與儲存格；線低／基準／高 → 本模型情境 C／B／A）"
    hdr(RE, 2, ["代號", "名稱", "線低", "線基準", "線高", "單位", "來源檔與儲存格", "本模型用途", "標記"])
    LR = {}
    USE = {"ship": "PL 全球人形出貨列（情境 A 讀高、B 讀基準、C 讀低）", "price": "PL 具身智能售價指數（÷ 2026 基準；只用斜率，不用絕對售價）",
           "cobot": "PL 全球協作裝機列（× 越疆占比 ＝ 六軸銷量）", "ref": "說明與對照，未進公式"}
    for i, (k, lab, lo, b, hi, u, f, cell, use) in enumerate(LINE_ROWS, 3):
        RE.cell(i, 1, k); RE.cell(i, 2, lab)
        for j, v in enumerate((lo, b, hi)):
            if v is not None: RE.cell(i, 3 + j, v).font = BLUE
        RE.cell(i, 6, u); RE.cell(i, 7, f + " " + cell); RE.cell(i, 8, USE[use]); RE.cell(i, 9, "Derived（線模型輸出）"); LR[k] = i
    i = 3 + len(LINE_ROWS) + 1
    RE.cell(i, 1, "本模型情境對應（Derived；PL 引用本區）").font = BOLD; i += 1
    hdr(RE, i, ["項目", "年度", "情境 A（線高）", "情境 B（線基準）", "情境 C（線低）", "說明"]); i += 1
    MAP = {}
    for y in range(2025, 2033):
        RE.cell(i, 1, "全球協作機器人裝機（台）"); RE.cell(i, 2, y)
        for j, s in enumerate(SC):
            RE.cell(i, 3 + j, f"=D{LR['IR.inst.cobot.2025']}" if y == 2025 else f"={LINE_COL[s]}{LR['IR.inst.cobot.' + str(y)]}")
        RE.cell(i, 6, "2025 為實績（三情境相同）；2026 起讀線模型低／基準／高"); MAP[("cobot", y)] = i; i += 1
    for y in range(2026, 2033):
        RE.cell(i, 1, "全球人形出貨（台）"); RE.cell(i, 2, y)
        for j, s in enumerate(SC): RE.cell(i, 3 + j, f"={LINE_COL[s]}{LR['SHIP_' + str(y)]}")
        RE.cell(i, 6, "直接讀線模型 SHIP 列"); MAP[("ship", y)] = i; i += 1
    p26 = f"$D${LR['HUM_PRICE_2026']}"
    for y in range(2026, 2033):
        RE.cell(i, 1, "全尺寸售價指數（÷ 2026 基準）"); RE.cell(i, 2, y)
        for j, s in enumerate(SC):
            L = LINE_COL[s]; r28, r30, r35 = (f"{L}{LR['HUM_PRICE_' + t]}/{p26}" for t in ("2028", "2030", "2035"))
            f = {2026: "=1", 2027: f"=SQRT({r28})", 2028: f"={r28}", 2029: f"=SQRT({r28}*{r30})", 2030: f"={r30}",
                 2031: f"={r30}*({r35}/({r30}))^(1/5)", 2032: f"={r30}*({r35}/({r30}))^(2/5)"}[y]
            RE.cell(i, 3 + j, f)
        RE.cell(i, 6, "2028、2030、2035 讀線模型；2027、2029 幾何內插；2031–2032 由 2030→2035 幾何內插"); MAP[("pidx", y)] = i; i += 1
    i += 1
    RE.cell(i, 1, "一致性對照（Derived）").font = BOLD; i += 1
    hdr(RE, i, ["項目", "本模型", "線模型", "比", "說明"]); i += 1
    RE.cell(i, 1, "六軸平均售價 FY2025（元／台）vs 線模型國產協作本體價基準"); RE.cell(i, 2, "=six_asp25*10000"); RE.cell(i, 3, f"=D{LR['BODY_COBOT']}"); RE.cell(i, 4, f"=B{i}/C{i}")
    RE.cell(i, 5, "不一致（自設值）：本公司招股書均價約為線模型基準的一半，落在線模型區間 2–15 萬元內；本公司六軸含小負載與桌面機型"); RE_ASP = i; i += 1
    RE.cell(i, 1, "六軸銷量 FY2025（台）占線模型 2025 全球協作裝機"); RE.cell(i, 2, f"=Hist!D{HROW['u6']}"); RE.cell(i, 3, f"=D{LR['IR.inst.cobot.2025']}"); RE.cell(i, 4, f"=B{i}/C{i}")
    RE.cell(i, 5, "公司稱 2025 年全球銷量份額 13.2%（灼識諮詢；含四軸與否未說明）；本列為六軸 ÷ IFR 口徑裝機，量級相符"); RE_SH = i; i += 1
    RE.cell(i, 1, "六軸營收年增 FY2026（情境 B）vs 線模型 2026 全球協作裝機年增"); RE.cell(i, 3, f"=D{LR['IR.inst.cobot.2026']}/D{LR['IR.inst.cobot.2025']}-1"); RE.cell(i, 4, f"=B{i}-C{i}")
    RE.cell(i, 5, "「比」欄為兩者差（百分點）：正值＝本公司成長快於線模型全球裝機，模型以占比上升吸收"); RE_CB = i; i += 1
    RE_NOTE = i
    RE.cell(i, 1, "與線模型不一致的自設值：(1) 六軸平均售價用公司招股書揭露的 3.82 萬元／台（經媒體轉述），不用線模型國產協作本體價基準 8 萬元；(2) FY2026 六軸銷量由營收 ÷ 售價換算，隱含占線模型全球協作裝機約兩成，高於公司引用的 2025 年份額 13.2%，原因是線模型 2026 年全球裝機只成長約一成四而本公司六軸營收成長約五成以上——本模型不改線模型裝機值，以占比呈現差異；(3) 具身智能不用線模型全尺寸售價的絕對值（公司產品含輪式、小型與多足機型，單價未揭露），只借用售價指數的斜率（Analogy）；(4) 四軸、複合機器人與其他在線模型沒有對應變數，以成長率自設；(5) 合併毛利率以公司實績與招股書目標區間為錨，不採線模型整機定價毛利率。其餘線變數（全球協作裝機、全球人形出貨）直接讀值。")
    i += 1
    RE_SCOPE = i
    RE.cell(i, 1, "實體 AI 分部比重（第四批補充第 5 點）：越疆為純機器人公司，五個產品別（六軸協作、四軸協作、複合機器人、具身智能機器人、其他）全屬實體 AI，占營收與占估值皆為全部，非多角化公司；評等主要由六軸協作機器人（線 2a；占 FY2025 營收約六成）的占比與售價、以及全公司費用能否收斂決定，具身智能（線 2b）是情境 A 的主要上行來源。")
    RE.column_dimensions["A"].width = 54; RE.column_dimensions["B"].width = 34; RE.column_dimensions["G"].width = 60; RE.column_dimensions["H"].width = 50

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：命題模組（六軸＝全球協作裝機 × 占比 × 售價；具身智能＝隨全球人形出貨金額）→ 產品別營收 → 標準損益表 → 現金流（百萬元人民幣；FY2023–FY2025 實績、FY2026＝上半年實績＋下半年假設、FY2027 起模型；國際財務報告準則）"
    PR = {}; rr = 3
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, (k, _) in enumerate(LABS)}
        for k, l in LABS: P.cell(R[k], 1, l)
        mc = "CDE"[SC.index(s)]   # 對帳頁情境欄
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1)
            cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            if y >= 2025: w("cbi", f"=對帳!{mc}{MAP[('cobot', y)]}")
            if y <= 2025:
                t = "fy" + str(y)[2:]
                w("rev", f"=h_rev_{t}")
                if y >= 2024:
                    for k in ("six", "four", "cmp", "emb", "ot"): w(k, f"=h_{k}_{t}")
                    w("chk", f"=ROUND(SUM({c}{R['six']}:{c}{R['ot']})-{c}{R['rev']},6)")
                if y == 2025:
                    w("p6", "=six_asp25"); w("u6", f"={cell('six')}/{cell('p6')}*100"); w("s6", f"={cell('u6')}/{cell('cbi')}")
                w("cogs", f"=h_cogs_{t}"); w("gp", f"={cell('rev')}-{cell('cogs')}"); w("sga", f"=h_opex_{t}"); w("op", f"=h_op_{t}")
                w("opx", f"={cell('gp')}-{cell('op')}"); w("ooi", f"={cell('sga')}-{cell('opx')}")
                w("pbt", f"=h_pbt_{t}"); w("nop", f"={cell('pbt')}-{cell('op')}"); w("tax", f"=h_tax_{t}"); w("ni", f"=h_ni_{t}")
                w("mi", f"={cell('pbt')}-{cell('tax')}-{cell('ni')}")
                w("sh", f"=h_wsh_{t}"); w("eps", f"=h_eps_{t}"); w("da", f"=h_da_{t}"); w("cx", f"=h_cx_{t}")
                if y >= 2024:
                    pt = "fy" + str(y - 1)[2:]
                    w("dwc", f"=(h_ar_{t}+h_inv_{t}-h_ap_{t})-(h_ar_{pt}+h_inv_{pt}-h_ap_{pt})")
                w("gm", f"={cell('gp')}/{cell('rev')}")
            elif y == 2026:
                w("six", f"=h_six_h126+h_six_h225*(1+six_h2g_{s})"); w("four", "=h_four_h126+h_four_h225*(1+four_h2g)")
                w("cmp", "=h_cmp_h126+h_cmp_h225*(1+cmp_h2g)"); w("emb", f"=h_emb_h126+emb_h2_{s}"); w("ot", "=h_ot_h126+oth_h2")
                w("p6", f"={prev('p6')}*(1+six_pg26)"); w("u6", f"={cell('six')}/{cell('p6')}*100"); w("s6", f"={cell('u6')}/{cell('cbi')}")
                w("eglob", f"=對帳!{mc}{MAP[('ship', y)]}"); w("pidx", f"=對帳!{mc}{MAP[('pidx', y)]}"); w("ers", "=1")
                w("gm", "=gm_fy26"); w("sga", "=opex_fy26"); w("ooi", "=ooi_fy26"); w("nop", "=nonop_fy26"); w("tax", "=tax_fy26"); w("mi", "=mi_fy26")
                w("sh", "=sh_v"); w("da", "=da_fy26"); w("cx", "=capex_fy26")
            else:
                w("s6", f"=MAX(0,{prev('s6')}+{'six_d27_' + s if y == 2027 else 'six_dl_' + s})"); w("p6", f"={prev('p6')}*(1+six_pg_{s})")
                w("u6", f"={cell('cbi')}*{cell('s6')}"); w("six", f"={cell('u6')}*{cell('p6')}/100")
                w("four", f"={prev('four')}*(1+four_g)"); w("cmp", f"={prev('cmp')}*(1+{'cmp_g27_' + s if y == 2027 else 'cmp_gl_' + s})")
                w("eglob", f"=對帳!{mc}{MAP[('ship', y)]}"); w("pidx", f"=對帳!{mc}{MAP[('pidx', y)]}")
                w("ers", f"=emb_rs27_{s}" if y == 2027 else f"=MAX(0,{prev('ers')}*(1+emb_rsg_{s}))")
                w("emb", f"=$F${R['emb']}*{cell('eglob')}/$F${R['eglob']}*{cell('pidx')}*{cell('ers')}")
                w("ot", f"={prev('ot')}*(1+oth_g)")
                w("gm", f"=gm_fy26+(gm_lt_{s}-gm_fy26)*MIN(1,({y}-2026)/4)")
                w("sga", f"={prev('sga')}*(1+gop_{s})+vopx*MAX(0,{cell('rev')}-{prev('rev')})"); w("ooi", f"=ooi_r*{cell('rev')}")
                w("nop", "=nonop"); w("tax", f"=MAX(0,{cell('pbt')})*tax_w"); w("mi", "=0"); w("sh", "=sh_v+ash_on*ash_sh")
                w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}")
            if y >= 2026:
                w("rev", f"=SUM({c}{R['six']}:{c}{R['ot']})")
                w("chk", f"=ROUND(SUM({c}{R['six']}:{c}{R['ot']})-{c}{R['rev']},6)")
                w("cogs", f"={cell('rev')}*(1-{cell('gm')})"); w("gp", f"={cell('rev')}-{cell('cogs')}")
                w("opx", f"={cell('sga')}-{cell('ooi')}")
                w("op", f"={cell('gp')}-{cell('opx')}"); w("pbt", f"={cell('op')}+{cell('nop')}"); w("ni", f"={cell('pbt')}-{cell('tax')}-{cell('mi')}")
                w("eps", f"={cell('ni')}/{cell('sh')}")
                w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
                w("fcff", f"={cell('op')}-MAX(0,{cell('op')})*tax_w+{cell('da')}-{cell('cx')}-{cell('dwc')}")
                w("div", f"=MAX(0,{cell('ni')})*div_r"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
            if y >= 2024:
                w("gr", f"={cell('rev')}/{prev('rev')}-1")
                w("nig", f'=IF({prev("ni")}<=0,"N/M（前一年虧損）",{cell("ni")}/{prev("ni")}-1)')
            w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
        P.cell(R["u6"], 2, "FY2025–FY2026＝營收 ÷ 平均售價；FY2027 起＝全球協作裝機 × 占比")
        P.cell(R["s6"], 2, "口徑比（本公司六軸 ÷ 線模型 IFR 口徑裝機），不是市占率")
        P.cell(R["p6"], 2, "FY2025 為招股書揭露（媒體轉述）；之後按年變化假設")
        P.cell(R["ers"], 2, "FY2026＝1；絕對份額需單價，未揭露")
        P.cell(R["emb"], 2, "FY2027 起＝FY2026 營收 × 全球人形出貨倍數 × 售價指數 × 相對份額")
        P.cell(R["gm"], 2, "FY2026 由上半年實績推得；FY2030 起為情境值，中間線性")
        P.cell(R["sga"], 2, "FY2027 起＝前一年 ×(1＋固定費用年增)＋變動費用率 × 營收增量")
        P.cell(R["ooi"], 2, "政府補助、增值稅退稅等；實績＝費用合計 − 營業費用淨額（含減值，Derived）")
        P.cell(R["opx"], 2, "實績＝毛利 − 營業利益（資料商口徑）")
        P.cell(R["nop"], 2, "實績＝稅前 − 營業利益；FY2025 含匯兌損失約 28、FY2026 含上半年匯兌損失 66")
        P.cell(R["tax"], 2, "FY2027 起只對正的稅前利益課稅；累計虧損抵減未建模")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 − MAX(0, 營業利益) × 稅率；股份支付不加回；利息收入不計")
        for k in ("s6", "gr", "gm", "opm", "nim", "nig"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        for y in YRS:
            for k in ("u6", "cbi", "eglob"): P[f"{COL[y]}{R[k]}"].number_format = "#,##0"
            for k in ("p6", "eps"): P[f"{COL[y]}{R[k]}"].number_format = "0.00"
            for k in ("pidx", "ers"): P[f"{COL[y]}{R[k]}"].number_format = "0.000"
        PR[s] = R; rr = b + len(LABS) + 2
    P.column_dimensions["A"].width = 52; P.column_dimensions["B"].width = 36
    RE.cell(RE_CB, 2, f"=PL!F{PR['B']['six']}/PL!E{PR['B']['six']}-1")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)；百萬元人民幣，每股先算人民幣再換港元"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（百萬元人民幣）"; D["B4"] = "=px*sh_v/fx_hc"
    D["A5"] = "負債 D（銀行借款＋租賃負債）"; D["B5"] = "=debt_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（2026-06-30）＝現金＋短期投資＋其他金融資產計入額 − 有息負債（＋A 股募資，開關）"; D["B10"] = "=cash_v+sti_v+oth_fin-debt_v+ash_on*ash_cash"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "評價用股數（百萬股；＋A 股發行，開關）"; D["B11"] = "=sh_v+ash_on*ash_sh"; dn("sh_val", "DCF!$B$11")
    D["A12"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B12"] = "=ROUND(((px*sh_v/fx_hc)*(rf+beta*(erp+crp))+debt_v*kd*(1-tax_w))/((px*sh_v/fx_hc)+debt_v)+wacc_adj-wacc,9)"
    for rr_ in range(3, 12): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0.00"
    DR = {}; rr = 14
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（營業利益）", "NOPAT", "＋折舊攤銷", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op']}"; D[f"{c}{b+1}"] = f"={c}{b}-MAX(0,{c}{b})*tax_w"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},9)"
            D[f"{c}{b+7}"] = j + 0.5; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=IF(tv_alt=1,G{b+5}*(1+g_tv)/(wacc-g_tv),B{t+1}*(1-g_tv/ronic)/(wacc-g_tv))"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金（2026-06-30）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × Stub 期年數）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("股權價值（百萬元人民幣）", f"=B{t+4}+B{t+5}+B{t+6}"),
                 ("每股價值（評價日，人民幣元）", f"=MAX(0,B{t+7})/sh_val"),
                 ("DCF 情境價值推到 12 個月後（港元；×(1＋ke)^t × 港元／人民幣 − 期間股利）", f"=B{t+8}*(1+ke)^t_tgt*fx_hc-dps_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M（EV≤0）\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=IF(G{b+1}>0,B{t+2}/G{b+1},\"N/M（NOPAT≤0）\")"),
                 ("淨現金＋Stub 占股權價值", f"=IF(B{t+7}>0,(B{t+5}+B{t+6})/B{t+7},\"N/M（股權價值≤0）\")")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 9, ps=t + 8, ev=t + 4, tvs=t + 10, chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+9}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 66

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = '="Val — 目標價（港元）：DCF（權重 "&TEXT(w_dcf,"0%")&"）＋ 同業 EV／營收法（Comparable，權重 "&TEXT(1-w_dcf,"0%")&"；FY2028 營收 × 同業中位數）；三情境權重 "&TEXT(w_A,"0%")&"／"&TEXT(w_B,"0%")&"／"&TEXT(w_C,"0%")&"；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"'
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}"); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後（港元）", [f"=dcf_{s}" for s in SC], "DCF 頁")
    cf = lambda s, k, c="G": f"PL!{c}{PR[s][k]}"
    r_ev = vrow("EV（FY2028 營收 × 同業 EV／營收中位數，百萬元人民幣）", [f"={cf(s,'rev','H')}*ms_all" for s in SC],
                "五個產品別同屬機器人整機，用同一組同業（優必選、達明、埃斯頓、斗山機器人、Rainbow Robotics）；倍數是現價 ÷ 往後 12 個月（FY2027）營收，目標價在 12 個月後，所以乘那時的往後 12 個月（FY2028）營收，與 DCF 同一時點")
    r_nct = vrow("目標時點淨現金（百萬元人民幣）＝2026-06-30 淨現金 ＋ Stub FCFF ＋ FY2027 FCFF", [f"=dcf_nc+{cf(s,'fcff','F')}*stub_frac+{cf(s,'fcff','G')}" for s in SC], "虧損期現金消耗計入；利息收入不計（偏保守）")
    r_cu = vrow("Comparable（未調整）：同業 EV／營收法（港元／股）", [f"=MAX(0,{L}{r_ev}+{L}{r_nct})/sh_val*fx_hc" for L in "BCD"], "股權價值 ÷ 評價用股數 × 港元／人民幣")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "相對倍數係數 1.00（未調整：缺歷史相對倍數）")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ (1 − DCF 權重) × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（港元）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權，進加權；同業 EV／營收法）", f"=E{r_ca}")
    r_px = one("現價（In 頁 px，港元）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（百萬元人民幣；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")   # 補充 7：跨頁範圍只寫一次工作表名
    V.cell(vr, 6, "＝PL 頁 FY2026–FY2030 五格相加（見下方檢查列）"); vr += 1
    r_gchk = vr; V.cell(vr, 1, "檢查：收支關卡 − PL 頁 FY2026–FY2030 五格逐格相加（應為 0）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=ROUND({'BCD'[j]}{r_gate}-(" + "+".join(f"PL!{c}{PR[s]['fcfad']}" for c in "FGHIJ") + "),6)")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_cov = one("收支缺口 ÷ 2026-06-30 淨現金（情境 B；>1＝現金不足以支應，需再融資）", f"=IF(B{r_vg}<0,-B{r_vg}/dcf_nc,0)", "模型未建融資模組；A 股發行（若完成）另增現金，見 Sens")
    r_liq = one("期間流動性：情境 B FY2030 年底估計淨現金（百萬元人民幣；不計利息收入）", f"=dcf_nc+PL!F{PR['B']['fcfad']}*stub_frac+SUM(PL!G{PR['B']['fcfad']}:J{PR['B']['fcfad']})", "2026-06-30 淨現金 ＋ Stub ＋ FY2027–FY2030 自由現金流；無新增舉債假設")
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級（港元）", f'=TEXT(px*(1+IF(B{r_up}>0.5,9,IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5))))),"0.00")&"／"&IF(B{r_up}<-0.5,"無（已為最低級）",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,-0.5)))),"0.00"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_pd1 = one("期間：模型折現（評價日 2026-12-31 → 2027-12-31，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_ncps = one("每股淨現金（港元；2026-06-30）", "=dcf_nc/sh_val*fx_hc", "現金＋短期投資 − 有息負債")
    r_ncpx = one("每股淨現金 ÷ 現價", f"=B{r_ncps}/px")
    r_evs = one("隱含 EV／營收：加權目標價隱含 EV ÷ 情境 B FY2027 營收", f"=(B{r_tp}*sh_val/fx_hc-dcf_nc)/PL!G{PR['B']['rev']}", "分母：模型情境 B FY2027 營收")
    r_pxs = one("現價 EV ÷ 情境 B FY2027 營收（倍）", f"=(px*sh_val/fx_hc-dcf_nc)/PL!G{PR['B']['rev']}", "分母：模型情境 B FY2027 營收")
    r_pxc = one("現價 EV ÷ 賣方共識 FY2027 營收（倍；顯示用）", "=(px*sh_val/fx_hc-dcf_nc)/cons_rev27", "只作對照")
    r_self = one("現價 EV／營收（情境 B FY2027）÷ 同業中位數", f"=B{r_pxs}/ms_all", "只作對照")
    r_gap = one("Comparable 目標價 ÷ DCF 目標價（倍）", f'=IF(B{r_dcft}>0,B{r_cmpt}/B{r_dcft},"N/M（DCF≤0）")', "兩法差距；DCF 價值大部分是帳上淨現金")
    r_b27 = one("模型情境 B FY2027 營收（百萬元人民幣）", f"=PL!G{PR['B']['rev']}", "")
    r_be = one("情境 B 營業利益首次轉正的年度", "=IFERROR(INDEX(PL!$F$" + str(PR['B']['op'] - len(LABS) - 0) + ":$L$" + str(PR['B']['op'] - len(LABS)) + ",1,1),\"\")", "")
    V.cell(r_be, 2, f'=IF(COUNTIF(PL!F{PR["B"]["op"]}:L{PR["B"]["op"]},">0")=0,"FY2032 以前未轉正","FY"&(2026+MATCH(TRUE,INDEX(PL!F{PR["B"]["op"]}:L{PR["B"]["op"]}>0,0),0)-1))')
    V.cell(r_be, 6, "公司招股書預計 2028 年扭虧（有利害關係方）；賣方（中信建投）亦為 2028 年")
    r_bea = one("情境 A 營業利益首次轉正的年度", f'=IF(COUNTIF(PL!F{PR["A"]["op"]}:L{PR["A"]["op"]},">0")=0,"FY2032 以前未轉正","FY"&(2026+MATCH(TRUE,INDEX(PL!F{PR["A"]["op"]}:L{PR["A"]["op"]}>0,0),0)-1))')
    r_bec = one("情境 C 營業利益首次轉正的年度", f'=IF(COUNTIF(PL!F{PR["C"]["op"]}:L{PR["C"]["op"]},">0")=0,"FY2032 以前未轉正","FY"&(2026+MATCH(TRUE,INDEX(PL!F{PR["C"]["op"]}:L{PR["C"]["op"]}>0,0),0)-1))')
    for rr_ in (r_up, r_a1, r_a2, r_a3): V[f"B{rr_}"].number_format = "+0.0%;-0.0%"
    V[f"B{r_ncpx}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.00"
    for rr_ in (r_ev, r_nct, r_gate):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.0"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_px, r_ncps): V[f"B{rr_}"].number_format = "#,##0.00"
    V.column_dimensions["A"].width = 72; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, gchk=r_gchk, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, ev=r_ev, nct=r_nct, pd2=r_pd2, evs=r_evs, gj=r_gj, cov=r_cov, wk=r_wk, self=r_self, px=r_px,
              pxs=r_pxs, pxc=r_pxc, b27=r_b27, ncps=r_ncps, ncpx=r_ncpx, gap=r_gap, be=r_be, bea=r_bea, bec=r_bec, liq=r_liq, vg=r_vg)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與賣方共識、公司招股書預測、線模型對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "賣方、公司或線模型", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 營收 vs 賣方共識", f"=PL!F{B_['rev']}", "=cons_rev26", "資料商彙整 7 位分析師（中期業績後更新；Interested-party），區間 739–863"),
          ("FY2027 營收 vs 賣方共識", f"=PL!G{B_['rev']}", "=cons_rev27", "同上；模型基準低於共識，差距主要在六軸占比與具身智能份額的假設"),
          ("FY2027 營收 vs 中信建投預測", f"=PL!G{B_['rev']}", "=citic_rev27", "單一券商（2026-08-31；Interested-party）"),
          ("FY2028 營收 vs 中信建投預測", f"=PL!H{B_['rev']}", "=citic_rev28", "同上"),
          ("FY2028 營收 vs 公司招股書扭虧情形", f"=PL!H{B_['rev']}", "=co_rev28", "公司預測（Interested-party）；上市委曾追問謹慎性。基準低於公司預測"),
          ("FY2028 具身智能營收 vs 公司招股書下限", f"=PL!H{B_['emb']}", "=co_emb28", "公司預測具身智能收入超 5 億元、占比超三成"),
          ("FY2028 淨利 vs 中信建投預測", f"=PL!H{B_['ni']}", "=citic_ni28", "模型基準 FY2028 仍虧損；券商與公司皆預計 2028 年扭虧"),
          ("FY2026 營業利益 vs 賣方共識", f"=PL!F{B_['op']}", "=cons_op26", "口徑：資料商營業利益（含其他經營收益，不含利息與匯兌）"),
          ("FY2026 淨利 vs 賣方共識", f"=PL!F{B_['ni']}", "=cons_ni26", "上半年實績 −105.72（含匯兌損失 66.14）"),
          ("FY2028 毛利率 vs 公司招股書目標區間中點", f"=PL!H{B_['gm']}", "=0.425", "公司目標 40%–45%（中點為算術平均；Derived）"),
          ("FY2028 費用合計 ÷ 營收 vs 公司招股書期間費用率目標中點", f"=PL!H{B_['sga']}/PL!H{B_['rev']}", "=0.375", "公司目標 35%–40%；模型基準高出甚多——公司計畫隱含費用幾乎零成長而營收倍增"),
          ("FY2026 具身智能換算銷量（台；每台營收為假設換算值）vs 線模型 2026 全球人形出貨", f"=PL!F{B_['emb']}/emb_asp*100", f"=對帳!D{LR['SHIP_2026']}", "每台營收 15 萬元為 Assumed 換算值（公司未揭露）；只看量級：約占全球出貨的百分之一"),
          ("六軸占線模型全球協作裝機比 FY2026 vs 公司引用的 2025 年全球銷量份額", f"=PL!F{B_['s6']}", "=0.132", "灼識諮詢（招股書委託；Interested-party）；口徑不同，見對帳頁"),
          ("加權目標價 vs 賣方共識目標價（港元）", "=tp", "=cons_tp", "8 家平均（更新 2026-08-26，當時股價約 21 港元）；股價 2026-11-20 曾跌至 14.40，目標價多未更新，只作歷史對照")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，建置腳本格點掃描＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"])
        fmt = "0.0%" if item["key"].startswith(("six_dl", "gop", "gm_lt")) else "0.00"
        for col in (3, 4):
            if isinstance(RC.cell(i, col).value, (int, float)): RC.cell(i, col).number_format = fmt
        i += 1
    RC.column_dimensions["A"].width = 62; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高或指定值），整本重建並以 LibreOffice 重算後讀加權目標價（不是閉式近似）；結果為常數快照"
    SE["A2"] = "build_id"; SE["A3"] = "模型狀態"; SE["A4"] = "In 頁輸入指紋（Sens 計算時）"; SE["A5"] = "In 頁輸入指紋（本檔即時）"
    SE["D5"] = f"=SUMPRODUCT(In!E4:E{LAST_IN},ROW(In!E4:E{LAST_IN}))"
    hdr(SE, 7, ["驅動", "設定", "鍵", "輸入值", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等"])
    if sens:
        SE["D2"] = sens["build_id"]; SE["D4"] = sens["fp"]
        SE["D3"] = f'=IF(AND(ABS(D5-D4)<1E-6,ABS(Val!B{r_tp}-{sens["base_tp"]})<0.005),"CURRENT","STALE")'
        sr = 8
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            if cs.get("val") is not None: SE.cell(sr, 4, cs["val"])
            SE.cell(sr, 5, cs["tp"]).number_format = "#,##0.00"; SE.cell(sr, 6, cs["tp"] / sens["base_tp"] - 1).number_format = "+0.0%;-0.0%"
            SE.cell(sr, 7, cs["dcf"]).number_format = "#,##0.00"
            SE.cell(sr, 8, (cs["dcf"] / sens["base_dcf"] - 1) if sens["base_dcf"] else 0).number_format = "+0.0%;-0.0%"
            SE.cell(sr, 9, cs["rt"]); sr += 1
        sr += 1
        SE.cell(sr, 1, "讀法：相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1；同一案例 DCF 單法與加權目標價並列（原則第 10 節第 32 條）。情境專屬驅動的敏感度低／高＝把情境 B 的值改為情境 C／A 的值。評等見最右欄。")
        SE.cell(sr + 1, 1, "說明：折舊、資本支出、營運資金隨營收等比例變動（第 44 條）。相對倍數係數基準即為 1.00（未調整），「相對倍數係數＝1」案例＝基準。A 股發行完成為事件型尾端案例（基準 0）。只作對照的列（賣方共識、公司預測、換算用每台營收）不列案例。cons_rev26 不列：賣方共識 FY2026 營收只作對照，不進模型。cons_tp 不列：賣方共識目標價只作對照，不進模型。")
    SE.column_dimensions["A"].width = 56; SE.column_dimensions["B"].width = 40

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("A 股創業板發行：過會後未提交註冊；若完成，股數增加約一成一、現金增加約 12 億元", "是（尾端 Sens，基準 0）", "事件未發生；未來新股不進基準每股價值", "證監會註冊公告、發行價"),
             ("股權爭議與治理：前共同創辦人公開指控招股書揭露不實（公司否認）；員工持股平台份額遭凍結", "否", "無可量化資料；可能影響 A 股註冊與團隊穩定", "法院裁定、交易所公告、核心人員異動"),
             ("價格競爭：六軸均價兩年下跌約三成；節卡、遨博等同業低價搶量", "是（售價年變化、毛利率情境）", "情境 C 與 Sens", "半年報毛利率、招股書均價更新"),
             ("費用無法收斂：歷史上每增加一元營收伴隨約五到八角費用，基準假設降到一角五分", "是（固定費用年增、變動費用率）", "扭虧時點是基準的承重假設", "半年報銷售與研發費用、員工數"),
             ("海外收入約占一半：關稅、出口管制與匯率（2026 上半年匯兌損失約 66 百萬元）", "部分（匯兌不預測；業外淨額區間）", "地區別營收未建模；港元現金部位大小未取得", "年報地區別營收、匯兌損益"),
             ("具身智能商業化不確定：訂單含框架性意向協議；單價與銷量未揭露", "是（相對份額情境、反解）", "邊界外，只給區間", "半年報具身智能營收、訂單轉化"),
             ("存貨快速累積（2026-06-30 329.5 百萬元，較年初增加約六成八）", "部分（營運資金率）", "跌價損失未建模（上半年已有存貨減值，毛利率影響約 1.5 個百分點）", "存貨周轉、存貨減值"),
             ("政府補助與增值稅退稅占營收約一成：政策變動會直接影響營業利益", "是（其他經營收益 ÷ 營收）", "Sens 有低／高案", "年報其他收入明細"),
             ("股份支付擴大（2026-02 授出約 864 萬份購股權，行使價 37.78 港元）", "部分（含在費用內，不加回）", "購股權價外，暫無稀釋；若重新定價會稀釋", "授予與重新定價公告")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 56; RK.column_dimensions["C"].width = 60

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([AR, SA_IS, SA_H, SA_BS, SA_CF, SA_ST, SA_FC, SINA, GLH, HUX, BJN, PAPER, BJB, ETN,
                            "港交所 2026-07-07 自願公告（截至 2026-06-30 止六個月未經審計營運數據）：具身智能累計客戶 231 家、上半年具身智能出貨金額超過 4,000 萬元 https://www1.hkexnews.hk/listedco/listconews/sehk/2026/0708/2026070800062_c.pdf",
                            CSV, LINE_I + "「下游取數」頁與「輸入」頁", LINE_H + "「下游取數」頁", UBT, TCM, EST, RBR, GEK,
                            "公司 2026 年中期報告（港交所披露易，2026-06-30；其他收入明細、金融資產與聯營公司）；未能擷取：創業板招股說明書原文（銷量、產能、分產品毛利率、募投明細）；2026 年 10 月證券變動月報表"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字）----------------
    RD["A1"] = f"越疆 Dobot（2432.HK）個股模型 {VER}｜build_id {{BID}}"
    RD["A2"] = '="資料截止日 2026-11-29（2025 年度業績公告、2026 中期業績的資料商與媒體轉錄；2026-06-30 資產負債表）；成品日 2026-12-31；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"0.00")&" 港元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：越疆的價值取決於兩件事——六軸協作機器人能否在售價持續下跌下靠放量與占比上升維持成長（六軸營收＝線模型全球協作裝機 × 越疆占比 × 平均售價），以及全公司費用能否收斂到讓營業利益轉正；具身智能機器人（營收隨線模型全球人形出貨金額 × 相對份額）是上行選項；四軸、複合機器人與其他以成長路徑建模"
    RD["A4"] = (f'="在 FY2027 六軸占比再升 "&TEXT(six_d27_B*100,"0.0")&" 個百分點（約 "&TEXT(PL!G{B_["u6"]},"#,##0")&" 台）、六軸均價每年 "&TEXT(six_pg_B,"+0%;-0%")&"、合併毛利率由 "&TEXT(gm_fy26,"0%")&" 收斂到 "&TEXT(gm_lt_B,"0%")&"、固定費用年增 "&TEXT(gop_B,"0%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"0.00")&" 港元（DCF "&TEXT(Val!B{r_dcft},"0.00")&"、同業 EV／營收法 "&TEXT(Val!B{r_cmpt},"0.00")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0.0")&" 百萬元人民幣）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 港元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = "失效條件（可觀察）：半年報銷售、行政與研發費用合計的年增降到一成以下且營收年增維持三成以上（扭虧提前，評等上修）；六軸均價年跌幅重回兩成或合併毛利率跌破四成（評等下修）；具身智能半年營收超過 1.5 億元且毛利率不低於公司平均；A 股完成發行；同業 EV／營收倍數（優必選、達明、埃斯頓）整體跌破 5 倍"
    RD["A7"] = "範圍：本模型讀線 2a 工業機器人線模型（全球協作裝機）與線 2b 人形線模型（全球出貨、全尺寸售價指數）；不讀 Siliconomics／Tokenomics／Wattonomics（算力線），自用 AI 讀法、對帳中旗標不適用。未建：融資模組（A 股發行只作尾端敏感度）、分產品毛利率（未取得）、季度與地區別頁、累計虧損抵稅。實體 AI 分部占營收與占估值皆為全部（純機器人公司）。HTML 展示層見 dist/ 同名 .html"
    RD["A8"] = (f'="證據邊界：現價的企業價值為情境 B FY2027 營收的 "&TEXT(Val!B{r_pxs},"0.0")&" 倍（同業中位數 "&TEXT(ms_all,"0.0")&" 倍；不含韓國的三家 "&TEXT(ms_xkr,"0.0")&" 倍）；每股淨現金 "&TEXT(Val!B{r_ncps},"0.00")&" 港元，為現價的 "&TEXT(Val!B{r_ncpx},"0%")&"。兩個方法差距很大：DCF 目標價 "&TEXT(Val!B{r_dcft},"0.00")&" 港元（價值大部分是帳上淨現金；情境 B 營業利益 "&Val!B{r_be}&"），同業 EV／營收法 "&TEXT(Val!B{r_cmpt},"0.00")&" 港元（同業倍數本身被本專案的同業模型判為偏高）。已揭露的只有到 2026 上半年的營收、毛利與費用；扭虧時點、占比與售價路徑都是假設，目標價點值不可靠，可靠的是「中立區間內、兩法方向相反」這個結構。"')
    for i in range(1, 9): RD.cell(i, 1).alignment = Alignment(wrap_text=True)
    RD.column_dimensions["A"].width = 160
    wb.save(path)
    return dict(VR=VR, PR=PR, DR=DR, KR=KR, LAST_IN=LAST_IN, MAP=MAP, HROW=HROW, LR=LR, RE=dict(asp=RE_ASP, sh=RE_SH, cb=RE_CB, note=RE_NOTE, scope=RE_SCOPE))


FAM = [("six_h2g", "六軸協作機器人營收 2026 下半年年增"), ("six_d27", "六軸占線模型全球協作裝機比的變化 FY2027（百分點）"), ("six_dl", "六軸占比每年變化 FY2028 起（百分點）"),
       ("six_pg", "六軸平均售價年變化 FY2027 起"), ("emb_h2", "具身智能機器人營收 2026 下半年（百萬元）"), ("emb_rs27", "具身智能相對份額 FY2027（FY2026＝1）"),
       ("emb_rsg", "具身智能相對份額年變化 FY2028 起"), ("cmp_g27", "複合機器人營收年增 FY2027"), ("cmp_gl", "複合機器人營收年增 FY2028 起"),
       ("gm_lt", "合併毛利率 FY2030 起"), ("gop", "固定費用年增 FY2027 起")]
LABS = [("u6", "六軸協作：銷量（台）"), ("cbi", "六軸協作：全球協作機器人裝機（台；線模型）"), ("s6", "六軸協作：占線模型全球協作裝機比"), ("p6", "六軸協作：平均售價（萬元／台）"),
        ("eglob", "具身智能：全球人形出貨（台；線模型）"), ("pidx", "具身智能：售價指數（線模型；2026＝1）"), ("ers", "具身智能：相對份額（FY2026＝1）"),
        ("six", "六軸協作機器人 營收"), ("four", "四軸協作機器人 營收"), ("cmp", "複合機器人 營收"), ("emb", "具身智能機器人 營收"), ("ot", "其他 營收"),
        ("rev", "營收（合併）"), ("chk", "檢查：分部合計 − 合併營收"), ("gr", "營收年增率"),
        ("cogs", "營業成本"), ("gp", "毛利"), ("gm", "毛利率"), ("sga", "銷售、行政與研發費用合計"), ("ooi", "減：其他經營收益（政府補助、退稅等）"), ("opx", "營業費用（淨額）"),
        ("op", "營業利益"), ("opm", "營業利益率"), ("nop", "業外淨額（利息收入、匯兌、財務成本等）"), ("pbt", "稅前利益"), ("tax", "所得稅"), ("mi", "少數股東損益"),
        ("ni", "稅後淨利（母公司）"), ("nim", "淨利率"), ("nig", "淨利年增率"),
        ("sh", "平均股數（百萬股）"), ("eps", "EPS（基本＝稀釋，人民幣元）"),
        ("da", "折舊攤銷"), ("cx", "資本支出"), ("dwc", "營運資金增加"), ("fcff", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）"),
        ("div", "股利"), ("fcfad", "自由現金流扣股利（收支關卡用）")]


# ---------------- 重算與讀值 ----------------
def recalc(paths, outdir):
    os.makedirs(outdir, exist_ok=True)
    for k in range(0, len(paths), 10):
        chunk = paths[k:k + 10]
        for attempt in (1, 2):
            try:
                subprocess.run(LO + ["--outdir", outdir] + chunk, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=175)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_dobot_profile"]); print("soffice 逾時，重試", attempt, flush=True)
                if attempt == 2: raise


def read_vals(path, meta):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; VR = meta["VR"]
    return dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value)


def run_cases(cases, sub):
    d = os.path.join(TMP, sub); shutil.rmtree(d, ignore_errors=True); raw = os.path.join(d, "raw"); rc = os.path.join(d, "rc"); os.makedirs(raw)
    paths = []; meta = None
    for i, ov in enumerate(cases):
        p = os.path.join(raw, f"c{i:03d}.xlsx"); meta = build(p, ov); paths.append(p)
    recalc(paths, rc)
    return [read_vals(os.path.join(rc, f"c{i:03d}.xlsx"), meta) for i in range(len(cases))]


def in_values(path, last):
    wb = openpyxl.load_workbook(path, data_only=True); ws = wb["In"]; out = {}
    for r in range(4, last + 1):
        k = ws.cell(r, 1).value
        if isinstance(k, str) and ws.cell(r, 5).value is not None:
            out[k] = (ws.cell(r, 4).value, ws.cell(r, 5).value, ws.cell(r, 6).value, ws.cell(r, 2).value, ws.cell(r, 9).value or "")
    return out


def scan_names(path):
    """第四批補充第 3 點：具名儲存格不得長得像儲存格位址，也不得以 R／C 接數字開頭。"""
    import re
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names.keys()) if hasattr(wb.defined_names, "keys") else [d.name for d in wb.defined_names.definedName]
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return len(names), bad


def gate_check(path, meta):
    """第四批補充 7：收支關卡三情境公式結尾不是工作表名接數字，且數值等於 PL 頁 FY2026–FY2030 五格相加。"""
    import re
    wf = openpyxl.load_workbook(path); wv = openpyxl.load_workbook(path, data_only=True)
    g = meta["VR"]["gate"]; out = []; ok = True
    for j, s in enumerate(SC):
        f = wf["Val"][f"{'BCD'[j]}{g}"].value; v = wv["Val"][f"{'BCD'[j]}{g}"].value
        tot = sum(wv["PL"][f"{c}{meta['PR'][s]['fcfad']}"].value for c in "FGHIJ")
        good = bool(re.search(r":\$?[A-Z]{1,2}\$?[0-9]+\)$", f)) and not re.search(r":(PL|Val|In)[0-9]+\)$", f) and "!" not in f.split(":")[1] and abs(v - tot) < 1e-6
        ok &= good; out.append(f"{s}：{f} ＝ {v:,.1f}（五格相加 {tot:,.1f}）")
    return ok, "；".join(out)


def main():
    os.makedirs(os.path.join(HERE, "dist"), exist_ok=True)
    shutil.rmtree(TMP, ignore_errors=True); os.makedirs(TMP)
    base_raw = os.path.join(TMP, "base.xlsx"); meta = build(base_raw)
    recalc([base_raw], os.path.join(TMP, "base_rc")); base_rc = os.path.join(TMP, "base_rc", "base.xlsx")
    base = read_vals(base_rc, meta); print("基準：", base, flush=True)
    iv = in_values(base_rc, meta["LAST_IN"]); ivE = {k: v[1] for k, v in iv.items()}
    fp = openpyxl.load_workbook(base_rc, data_only=True)["Sens"]["D5"].value
    if "--base-only" in sys.argv:
        wbb = openpyxl.load_workbook(base_rc, data_only=True); P = wbb["PL"]; V = wbb["Val"]
        for s in SC:
            R = meta["PR"][s]
            for k in ("u6", "s6", "p6", "six", "four", "cmp", "emb", "ot", "rev", "gm", "sga", "ooi", "op", "ni", "fcff"):
                print(s, k, [round(P[f"{COL[y]}{R[k]}"].value, 4) if isinstance(P[f"{COL[y]}{R[k]}"].value, (int, float)) else P[f"{COL[y]}{R[k]}"].value for y in YRS])
        for r in range(1, V.max_row + 1):
            if V.cell(r, 1).value: print(V.cell(r, 1).value[:40], [V.cell(r, c).value for c in range(2, 6)])
        print({k: ivE[k] for k in ("evs_9880", "evs_4585", "evs_002747", "evs_454910", "evs_277810", "evs_2590", "ms_all", "ms_xkr", "ms_kr")})
        D = wbb["DCF"]
        for r in range(1, D.max_row + 1):
            if D.cell(r, 1).value: print(str(D.cell(r, 1).value)[:30], [D.cell(r, c).value for c in range(2, 8)])
        return
    if "--post" in sys.argv:   # 只重跑展示層、核對與 README（沿用 sens.json 與現有成品）
        sens = json.load(open(os.path.join(HERE, "sens.json"))); revs = sens["revs"]
        meta = build(os.path.join(TMP, "meta.xlsx"), {}, sens, revs); errs = []
        return post(meta, sens, errs)
    specs = []
    for k, (lo, e, hi, lab, note) in iv.items():
        if "只作對照，不進模型" in (lab + note): continue
        for side, val in (("敏感度低", lo), ("敏感度高", hi)):
            if isinstance(val, (int, float)) and isinstance(e, (int, float)) and abs(val - e) > 1e-12:
                specs.append(dict(drv=f"{lab}（{side}）", set=f"{k}＝{val:.4g}（基準 {e:.4g}）", key=k, val=val, ov={k: val}))
    fam = [f for f, _ in FAM]
    for s, nm in (("A", "樂觀"), ("C", "保守")):
        specs.append(dict(drv=f"情境 B 的全部情境驅動改為情境 {s}（{nm}）值", set=f"情境 B 的占比、售價、成長、毛利率、費用列全改為情境 {s} 值", key=" ".join(f"{k}_B" for k in fam), val=None,
                          ov={f"{k}_B": ivE[f"{k}_{s}"] for k in fam}))
    specs.append(dict(drv="同業倍數只用不含韓國的三家中位數（優必選、達明、埃斯頓）", set=f"ms_all＝{ivE['ms_xkr']:.4g}", key="ms_all", val=ivE["ms_xkr"], ov={"ms_all": ivE["ms_xkr"]}))
    specs.append(dict(drv="同業倍數只用韓國兩家平均（斗山機器人、Rainbow Robotics）", set=f"ms_all＝{ivE['ms_kr']:.4g}", key="ms_all", val=ivE["ms_kr"], ov={"ms_all": ivE["ms_kr"]}))
    specs.append(dict(drv="同業倍數降為 2 倍（約為現價隱含倍數的四成；倍數向下重估）", set="ms_all＝2", key="ms_all", val=2.0, ov={"ms_all": 2.0}))
    specs.append(dict(drv="相對倍數係數＝1（基準即為 1）", set="rel_k＝1", key="rel_k", val=1.0, ov={"rel_k": 1.0}))
    specs.append(dict(drv="費用依公司招股書計畫（FY2027 起固定費用零成長、變動費用率 5%）", set="gop_B＝0、vopx＝0.05", key="gop_B vopx", val=None, ov={"gop_B": 0.0, "vopx": 0.05}))
    specs.append(dict(drv="費用延續歷史（固定費用年增 8%、變動費用率 30%）", set="gop_B＝0.08、vopx＝0.30", key="gop_B vopx", val=None, ov={"gop_B": 0.08, "vopx": 0.30}))
    for s in SC:
        specs.append(dict(drv=f"只看情境 {s}", set=f"w_{s}＝1，其餘 0", key=f"w_{s}", val=None, ov={f"w_{x}": (1.0 if x == s else 0.0) for x in SC}))
    print("Sens 案例數：", len(specs), flush=True)
    res = run_cases([s["ov"] for s in specs], "sens")
    cases = []
    for s, r in zip(specs, res):
        cases.append(dict(drv=s["drv"], set=s["set"], key=s["key"], val=s["val"], tp=r["tp"], dcf=r["dcf"], rt=r["rt"]))
        print(f"  {s['drv'][:44]:44s} {r['tp']:8.2f} {r['tp'] / base['tp'] - 1:+.1%} {r['rt']}", flush=True)
    # 反解：格點掃描（整本重算）＋線性內插
    up0 = base["up"]
    tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    GRID = {"ms_all": ([0.5, 1.5, 3.0, 4.5, ivE["ms_all"], 8.0, 11.0, 15.0], "同業 EV／營收倍數（三情境同動；只影響 Comparable）", "{:.1f}"),
            "gop_B": ([-0.06, -0.03, 0.0, 0.02, 0.05, 0.09, 0.14], "情境 B 固定費用年增（FY2027 起；情境 A／C 不動）", "{:.0%}"),
            "six_dl_B": ([-0.04, -0.02, 0.0, 0.015, 0.04, 0.07, 0.11], "情境 B 六軸占比每年變化（FY2028 起；FY2027 不動；情境 A／C 不動）", "{:.1%}"),
            "gm_lt_B": ([0.30, 0.36, 0.43, 0.50, 0.57], "情境 B 合併毛利率 FY2030 起（情境 A／C 不動）", "{:.0%}")}
    for key, (grid, note, gf) in GRID.items():
        rr = run_cases([{key: x} for x in grid], "solve_" + key); ups = [r["up"] for r in rr]
        for lab, tgt in ((f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), ("目標價＝現價（上檔 0%）", 0.0),
                         (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = None
            for j in range(len(grid) - 1):
                a, b_ = ups[j] - tgt, ups[j + 1] - tgt
                if a == 0: x = grid[j]; break
                if a * b_ < 0: x = grid[j] + (grid[j + 1] - grid[j]) * (-a) / (b_ - a); break
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"格點 {gf.format(grid[0])}～{gf.format(grid[-1])} 內無解", base=ivE[key], note=note))
            print("反解", key, lab, x, flush=True)
    h = hashlib.sha1(json.dumps([list(map(str, x)) for x in ROWS], ensure_ascii=False).encode() + open(__file__, "rb").read()).hexdigest()[:8]
    bid = f"{VER}+{h}"
    sens = dict(build_id=bid, fp=fp, base_tp=base["tp"], base_dcf=base["dcf"], base=base, cases=cases, revs=revs)
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    fin_raw = os.path.join(TMP, "final", NAME); os.makedirs(os.path.dirname(fin_raw), exist_ok=True)
    meta = build(fin_raw, {}, sens, revs)
    wb = openpyxl.load_workbook(fin_raw); wb["README"]["A1"] = wb["README"]["A1"].value.replace("{BID}", bid); wb.save(fin_raw)
    recalc([fin_raw], os.path.join(TMP, "final_rc"))
    for f in glob.glob(os.path.join(HERE, "dist", "*.xlsx")):
        if f != OUT: print("注意：dist 另有檔案", f)
    shutil.copy(os.path.join(TMP, "final_rc", NAME), OUT)
    fin = read_vals(OUT, meta); print("成品：", OUT, fin, "build_id", bid)
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    ERR = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!")
    errs = [f"{ws.title}!{c.coordinate}={c.value}" for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value in ERR or c.value.startswith("Err:"))]
    print("錯誤值：", len(errs), errs[:10])
    return post(meta, sens, errs)


def post(meta, sens, errs):
    wbv = openpyxl.load_workbook(OUT, data_only=True); Hs = wbv["Hist"]; HROW = meta["HROW"]
    json.dump(dict(company="越疆 Dobot", ticker="2432.HK", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="FY2025", value=round(Hs[f"D{HROW[k]}"].value, 3), unit="百萬元人民幣", source=AR)
                                      for n, l, k in (("六軸協作機器人", "六軸協作機器人 營收", "six"), ("四軸協作機器人", "四軸協作機器人 營收", "four"),
                                                      ("複合機器人", "複合機器人 營收", "cmp"), ("具身智能機器人", "具身智能機器人 營收", "emb"), ("其他", "其他 營收", "ot"))],
                   sublines=[], check_labels=["檢查：分部合計 − 合併營收"],
                   note="公司為單一營運部門，年度業績公告按產品別揭露收入（六軸協作機器人、四軸協作機器人、複合機器人、具身智能機器人、其他）；本模型以產品別為營收分部。FY2024、FY2025 為公告值（合計等於合併營收）；2026 上半年產品別取自媒體轉述中期業績，「其他」為殘差；FY2023 產品別未取得（PL 頁該年只有合併營收）。Hist 頁另有 FY2024、FY2025、H1'25、H1'26 產品別合計 − 營收核對列（皆為 0）。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    nn, bad = scan_names(OUT)
    name_scan = f"具名儲存格 {nn} 個；命中位址樣式或 R／C 接數字開頭 {len(bad)} 個" + (f"：{bad}" if bad else "")
    print(name_scan)
    gok, gtxt = gate_check(OUT, meta); print("收支關卡公式檢查：", "通過" if gok else "未通過", gtxt)
    HTML = OUT[:-5] + ".html"
    for cmd in (["physical_ai/dobot/gen_html_json.py"], ["tools/company_html/build_company_html.py", HERE]):
        subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], cwd=ROOT, check=True)
    rc = 1 if (errs or bad or not gok) else 0
    checks = [("錯誤值掃描（建置腳本）", f"錯誤值 {len(errs)} 格", 0 if not errs else 1), ("具名儲存格命名掃描（建置腳本；第四批補充第 3 點）", name_scan, 0 if not bad else 1),
              ("收支關卡跨頁範圍公式檢查（建置腳本；第四批補充 7）", gtxt, 0 if gok else 1)]
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT, "--html", HTML], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE], ["tools/company_html/check_company_html.py", HERE],
                ["tools/company_html/check_layout_v13.py", HTML, "--xlsx", OUT]):
        p = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], cwd=ROOT, capture_output=True, text=True)
        out = (p.stdout + p.stderr).strip().replace(ROOT + "/", "")
        print("==>", cmd[0], "結束碼", p.returncode); print(out[-1500:])
        lines = [l for l in out.splitlines() if l.strip()]
        summ = " ".join(lines[-3:]) if lines else ""
        checks.append((os.path.relpath(os.path.join(ROOT, cmd[0]), ROOT) + (" --require-keycol" if "--require-keycol" in cmd else "") + (" --strict" if "--strict" in cmd else ""), summ[:400], p.returncode))
        rc |= p.returncode
    import write_readme_dobot
    write_readme_dobot.write(OUT, meta, sens, checks)
    sys.exit(rc)


if __name__ == "__main__":
    sys.path.insert(0, HERE)
    main()
