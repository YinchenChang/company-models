# 產生 physical_ai/hota/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 台股模型對外不公開目標價：本頁不引用任何目標價儲存格（Val 的 DCF／Comparable／情境／加權目標價、翻轉價、WACC 9% 目標價，
# DCF 頁股權價值與每股價值，Sens 的目標價欄與快照基準值，README 含目標價的列）；結尾以 FORBID 檢查。
# 用法：python3 physical_ai/hota/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/hota/html.json
import glob, json, os, re, sys
import openpyxl
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl

HERE = os.path.dirname(os.path.abspath(__file__))
X = sys.argv[1] if len(sys.argv) > 1 else sorted(glob.glob(os.path.join(HERE, "dist", "*.xlsx")))[0]
wb = openpyxl.load_workbook(X, data_only=True)
P, V, I, D, SE, RC, Q, RD = wb["PL"], wb["Val"], wb["In"], wb["DCF"], wb["Sens"], wb["Recon"], wb["Q"], wb["README"]


def find(ws, text, start=1, col=1, exact=True):
    for r in range(start, ws.max_row + 1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and (v == text if exact else v.startswith(text)):
            return r
    raise KeyError(f"{ws.title}: {text}")


IN = {I.cell(r, 1).value: r for r in range(1, I.max_row + 1) if isinstance(I.cell(r, 1).value, str)}
def inr(k): return IN[k]
def iv(k, f=""): return f"@In!E{inr(k)}" + (f"|{f}" if f else "")
def il(k): return f"@In!B{inr(k)}"
def nourl(sh, coord, f=""):
    v = wb[sh][coord].value
    return "（出處含網址，見 xlsx）" if isinstance(v, str) and "http" in v else f"@{sh}!{coord}" + (f"|{f}" if f else "")


LABS = {"auto": "營收：汽車傳動零件", "oth_core": "其他：既有業務（機車、農機、電動自行車、航太、半導體設備等；子列）", "robot": "其他：機器人減速機（命題子列，增量）", "oth": "營收：其他",
        "rev": "營收（合併）", "chk1": "檢查：分部合計 − 合併營收（應為 0）", "chk2": "檢查：子列合計 − 其他（應為 0）", "gr": "營收年增率", "cogs": "營業成本", "gp": "毛利",
        "gm": "毛利率", "opex": "營業費用", "opr": "營業費用率", "op": "營業利益", "opm": "營業利益率", "fin": "業外收支淨額", "pbt": "稅前利益", "tax": "所得稅", "mi": "非控制權益損益",
        "ni": "稅後淨利（歸屬母公司）", "nim": "淨利率", "sh": "加權平均股數（百萬股）", "eps": "EPS（基本，元）", "nig": "淨利年增率", "pai": "實體 AI 分部（機器人減速機）占合併營收",
        "da": "折舊與攤銷", "cx": "資本支出", "dwc": "營運資金增加", "fcff": "FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加）", "div": "發放現金股利",
        "fcfad": "自由現金流扣稅後利息與股利（收支關卡用）", "eq": "歸屬母公司權益（年底）", "bvps": "每股淨值（年底，元）", "hmkt": "參考：全球諧波減速機市場規模（百萬美元；線 6）"}
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = dict(hdr=h + 1, **{k: find(P, t, h) for k, t in LABS.items()})
B = PR["B"]
YC = "CDEFGHIJKL"   # PL：C＝FY2023 … L＝FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VR = {k: find(V, t, exact=False) for k, t in dict(dcfr="DCF 情境價值推到 12 個月後", pb="Comparable P/B 法", evs="Comparable EV／營收法", cu="Comparable（未調整）", ca="Comparable（相對倍數調整後，進加權）",
                                                    tps="各情境目標價", tp="加權目標價（元）", dcf="DCF 目標價（情境加權）", cmp="Comparable 目標價（情境加權", px="現價（In 頁股價）", up="上檔空間",
                                                    rt="估值評等（只看上檔空間）", gate="收支關卡：", vg="入不敷出判定用：情境 B 合計", gj="入不敷出判定", rec="投資建議", dist="距最近級距邊界", bnd="翻轉目標價",
                                                    a1="上檔三段歸因：DCF 貢獻", a2="上檔三段歸因：未調整 Comparable 貢獻", a3="上檔三段歸因：相對倍數調整貢獻", pd2="期間：持有", wk="WACC／ke／g／RONIC",
                                                    pbx="現價 ÷ 情境 B FY2026 年底每股淨值", pbr="和大現行 P/B ÷", evr="和大現行 EV／營收 ÷", nde="淨負債 ÷ 股權市值", e27="情境 B FY2027 EPS",
                                                    op30="情境 B FY2030 營業利益率", pai="實體 AI 分部（機器人減速機）占 FY2026", pai30="實體 AI 分部占 FY2030", paiv="實體 AI 分部占估值比重",
                                                    aut="汽車傳動零件占 FY2027", tvs="終值占企業價值", w9u="WACC 改為 9%：上檔空間", w9r="WACC 改為 9%：估值評等", w9t="WACC 改為 9%：加權目標價").items()}
VR["tp"] = find(V, "加權目標價（元）")
VR["up"] = find(V, "上檔空間")
VR["rec"] = find(V, "投資建議")
VR["gj"] = find(V, "入不敷出判定")
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")

DB = find(D, "情境 B（基準）")
DK = {k: find(D, t) for k, t in dict(ke="ke（股權成本）", e="股權市值 E（新台幣百萬元）", dd="負債 D（有息借款含融資租賃）", kd="稅後 kd", wacc="WACC", g="永續成長率 g＝MIN(上限, 無風險利率)＋加減", ronic="RONIC",
                                       nc="淨現金＋長期投資（負值＝淨負債；推算至 2026-09-30）", dw="負債 ÷（負債＋股權市值）").items()}
DT = dict(pvx="明確期現值合計", tv="終值（FY2032 年底）", pvtv="終值現值", ev="企業價值 EV", eq="股權價值", psv="每股價值（評價日；股權價值為負時以 0 計）",
          d12="DCF 情境價值推到 12 個月後（×(1＋ke)^t − 期間股利）", tvsh="終值占 EV", alt="終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到 12 個月後）",
          stub="＋Stub 期 FCFF（FY2026 FCFF × Stub 比例）", nci="− 非控制權益（帳面值）", ncash="＋淨現金＋長期投資（負值＝淨負債；推算至 2026-09-30）")
DBR = {k: find(D, t, DB) for k, t in DT.items()}
DA, DC = find(D, "情境 A（樂觀）"), find(D, "情境 C（保守）")
def dsc(k):
    t = D.cell(DBR[k], 1).value
    return [f"@DCF!B{find(D, t, DA)}", f"@DCF!B{DBR[k]}", f"@DCF!B{find(D, t, DC)}"]

# ---------------- 敏感度（只引用相對基準百分比、上檔空間與評等，不引用目標價欄） ----------------
SH = find(SE, "驅動")
s_rows = [r for r in range(SH + 1, SE.max_row + 1) if isinstance(SE.cell(r, 5).value, (int, float))]
lo = [r for r in s_rows if str(SE.cell(r, 1).value).endswith("（低）")]
hi = [r for r in s_rows if str(SE.cell(r, 1).value).endswith("（高）")]
oth = [r for r in s_rows if r not in lo and r not in hi]
s_end = max(s_rows)
TOR = {"type": "tornado", "sheet": "Sens", "label_col": "A", "value_col": "E", "fmt": "sp1"}
def big(rs): return [r for r in rs if abs(SE.cell(r, 5).value) >= 0.1]
def small(rs): return [r for r in rs if abs(SE.cell(r, 5).value) < 0.1]
def main_tor(side, rs):
    if big(rs):
        return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（變動達兩位數百分比的案例）", rows=",".join(map(str, big(rs))))
    return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（沒有變動達兩位數百分比的案例；列出影響最大者）", rows=",".join(map(str, sorted(rs, key=lambda r: -abs(SE.cell(r, 5).value))[:1])))
W9 = find(SE, "WACC 改為 9%", exact=False)
sens_blocks = [main_tor("低", lo), main_tor("高", hi),
               {"type": "note", "parts": ["@Sens!A1", "。本頁只列相對基準的百分比、上檔空間與估值評等，不列目標價（台股）。"]},
               {"type": "table", "caption": "WACC 改為九個百分點時的評等（敏感度案例；目標價依台股規則不公開）", "head": ["項目", "數值"],
                "rows": [[f"@Val!A{VR['w9u']}", vv("w9u", "B", "sp1")], [f"@Val!A{VR['w9r']}", vv("w9r")], [f"@Sens!A{W9}", f"@Sens!E{W9}|sp1"]]},
               {"type": "kv", "items": [["@Sens!A4", "@Sens!D4"]]}]
if oth:
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、WACC 改為九個百分點、終值替代法", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in small(rs) if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True,
                                summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（相對基準、上檔空間與估值評等）",
                    "head": [f"@Sens!{c}{SH}" for c in "ABEHI"],
                    "rowgen": {"sheet": "Sens", "rows": f"{SH + 1}-{s_end}", "cols": ["A", "B", "E", "H", "I"], "fmts": ["", "", "sp1", "", "sp1"]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['up']}", vv("up", "B", "sp1"), ["估值評等 ", vv("rt")]],
                  [il("px"), iv("px", "n2"), ["股價基準日 ", iv("px_date")]],
                  [f"@Val!A{VR['vg']}", vv("vg", "B", "n0"), ["百萬元，收支關卡", vv("gj")]]],
        "note": ["上檔空間 ", vv("up", "B", "sp1"), "，距評等邊界 ", vv("dist", "B", "n1"), " 個百分點；本業虧損且淨負債是市值的 ", vv("nde", "B", "n1"),
                 " 倍，基準情境現金流為負，價值主要來自同業淨值比。機器人減速機占營收很小，結論不靠實體 AI。台股不公開目標價。"]}

QR = {k: find(Q, t, exact=False) for k, t in dict(rev="營收", gm="毛利率", op="營業利益", opm="營業利益率", eps="基本 EPS").items()}
thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "合併營收依業務堆疊（新台幣百萬元）與營業利益率：FY2026–FY2032（情境 B）", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("auto", "#0b7a80"), ("oth_core", "#6fa8dc"), ("robot", "#c29a2b"))],
     "lines": [{"name": [f"@PL!A{B['opm']}"], "y": pl("opm", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝汽車傳動零件、其他既有業務、機器人減速機（命題子列），合計等於合併營收；折線＝情境 B 營業利益率（右軸）。這是模型輸出，非獨立證據。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：FY2030 毛利率（情境 B ", iv("gm_fy30_B", "p0"), "）、汽車傳動零件 FY2027 年增（", iv("autg_fy27_B", "p0"), "）、基準情境套用的股價淨值比（", iv("pbm_B", "n2"),
         " 倍）與 EV／營收（", iv("evsm_B", "n2"), " 倍）。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8", " ", "@README!A9"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：上檔空間 ", vv("up", "B", "sp1"), "（DCF 貢獻 ", vv("a1", "B", "sp1"), "、Comparable 貢獻 ", vv("a2", "B", "sp1"), "），投資建議", vv("rec"), "；距評等邊界 ", vv("dist", "B", "n1"), " 個百分點。"],
        ["財務：最近一季營收 ", f"@Q!F{QR['rev']}|n0", " 百萬元、毛利率 ", f"@Q!F{QR['gm']}|p1", "、每股盈餘 ", f"@Q!F{QR['eps']}|n2", " 元；淨負債是股權市值的 ", vv("nde", "B", "n1"), " 倍。"],
        ["淨值：現價是年底每股淨值的 ", vv("pbx", "B", "n2"), " 倍，同業中位數 ", iv("pb_med", "n2"), " 倍，但同業有獲利、和大虧損；EV／營收則是同業中位數的 ", vv("evr", "B", "n2"), " 倍。"],
        ["實體 AI：機器人減速機占 FY2026 營收 ", vv("pai", "B", "p1"), "（未揭露），情境 B FY2030 占 ", vv("pai30", "B", "p1"), "；結論不靠實體 AI。"],
        "@README!A11"]},
    {"type": "note", "parts": ["@README!A10"]},
    {"type": "h3", "text": "失效條件與範圍"},
    {"type": "note", "parts": ["@README!A6"]},
    {"type": "note", "parts": ["@README!A7"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "compare", "title": "上檔空間與歸因，以及現價對淨值與營收的倍數（本模型目標價依台股規則不公開；現價見頁首）",
     "groups": [{"name": "上檔空間與歸因", "fmt": "sp1", "items": [{"name": "加權上檔空間", "v": vv("up")}, {"name": "DCF 貢獻", "v": vv("a1")}, {"name": "Comparable 貢獻", "v": vv("a2")},
                                                              {"name": "WACC 改為九個百分點時的上檔空間", "v": vv("w9u")}]},
                {"name": "倍數（倍）", "fmt": "n2", "items": [{"name": "現價 ÷ 年底每股淨值", "v": vv("pbx")}, {"name": "同業股價淨值比中位數", "v": iv("pb_med"), "ref": True},
                                                       {"name": "和大現行 EV／營收", "v": iv("evs_self")}, {"name": "同業 EV／營收中位數", "v": iv("evs_med"), "ref": True}]}],
     "caption": "左組：加權上檔空間與 DCF、Comparable 兩段貢獻（相對倍數未調整，貢獻為零；兩段合計等於上檔空間），以及 WACC 改為九個百分點的敏感度案例。右組：和大對同業的淨值與營收倍數，灰色為同業（資料商）。"},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("px", "n2"), ("up", "sp1"), ("rt", ""), ("vg", "n0"), ("gj", ""), ("rec", ""), ("dist", "n1"), ("w9u", "sp1"), ("w9r", ""))]},
    {"type": "note", "parts": ["@README!A9", "。同業倍數取自資料商統計頁並換算到股價基準日；Schaeffler 報價日未取得。"]},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"], [f"@DCF!A{DK['dw']}", f"@DCF!B{DK['dw']}|p1"]]},
    {"type": "table", "caption": "DCF 彙總（新台幣百萬元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n0"), ("pvtv", "n0"), ("ev", "n0"), ("ncash", "n0"), ("nci", "n0"))]},
    {"type": "table", "collapse": True, "summary": "展開：折現率組成、淨負債與股數（淨負債為推算）", "head": ["項目", "數值"],
     "rows": [[il(k), iv(k, f)] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("kd", "p2"), ("sh_v", "n2"), ("nd_v", "n0"), ("debt_w", "n0"), ("nci_v", "n0"), ("ltinv_v", "n0"), ("eq_q3", "n0"), ("fcf_q3", "n0"))]
             + [[f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n0"], [f"@DCF!A{DBR['stub']}", f"@DCF!B{DBR['stub']}|n0"]]},
    {"type": "table", "caption": "上檔歸因、倍數與實體 AI 比重", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("pd2", "n2"), ("pbx", "n2"), ("pbr", "n2"), ("evr", "n2"), ("nde", "n2"), ("e27", "n2"),
                                                            ("op30", "p1"), ("wk", ""), ("pai", "p1"), ("pai30", "p1"), ("paiv", "p1"), ("aut", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：同業股價淨值比、EV／營收與中位數（資料商；換算至股價基準日）", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}")] for k in ("pb_shh", "pb_zdl", "pb_nxt", "pb_hiwin", "pb_tuopu", "pb_med", "evs_shh", "evs_zdl", "evs_nxt", "evs_hiwin", "evs_tuopu", "evs_sha", "evs_med", "evs_auto", "pbm_A", "pbm_B", "pbm_C", "evsm_A", "evsm_B", "evsm_C", "pb_self", "evs_self")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與評等規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_dcf", "p0"), ("w_pb", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n2"), ("t_tgt", "n2"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使上檔空間為零（模型價值等於現價）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RV0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "opex", "opr", "op", "opm", "fin", "pbt", "tax", "ni", "nim", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opr", "opm", "nim", "nig"}
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（新台幣百萬元）× 情境 A／B／C 與毛利率（情境 B）：FY2024–FY2032", "x": f"@PL!D{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s, "D"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['gm']}", "（情境 B）"], "y": pl("gm", "B", "D"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 毛利率（右軸）。FY2024–FY2025 為實績（FY2025 為重編後），FY2026 為前三季實績加第四季模型（三情境相同），分化從 FY2027 開始。"},
    {"type": "note", "parts": ["會計口徑：IFRS（台灣上市公司申報口徑，即當地 GAAP）；本模型沒有 Non-GAAP 調整指標。FY2025 為重編後數字；虧損年度不計所得稅；非控制權益損益在 FY2027 起以零計。"]},
    {"type": "table", "caption": "標準損益表（IFRS；新台幣百萬元，EPS 為元）：FY2023–FY2025 實績、FY2026 前三季實績加第四季模型、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + ("p1" if k in PCT else "n2" if k in ("eps", "sh") else "n0") for c in STD] for k in STDROWS]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（新台幣百萬元）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（新台幣百萬元）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "毛利率", "fmt": "p1", "rows": {s: pl("gm", s, "F") for s in "ABC"}},
                 {"name": "每股盈餘（元）", "fmt": "n2", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "每股淨值（元）", "fmt": "n2", "rows": {s: pl("bvps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣稅後利息與股利（新台幣百萬元；收支關卡用）", "fmt": "n0", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流與權益（新台幣百萬元）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['bvps']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n0"] * len(STD[3:]), "row_fmt": {str(B["bvps"]): {c: "n2" for c in STD[3:]}}}}]}

def ptab(cap, keys):
    return {"type": "table", "caption": cap, "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]}

SCNF = [("autg_fy27", "p0"), ("autg_fy28", "p0"), ("autg_mid", "p0"), ("autg_lt", "p0"), ("othg_nr", "p0"), ("othg_mid", "p0"), ("othg_lt", "p0"), ("rshr", "p1"), ("gm_fy27", "p1"), ("gm_fy30", "p1")]
drivers = {"id": "drivers", "title": "驅動因子：汽車傳動零件、其他業務與機器人減速機 → 合併營收與利潤", "blocks": [
    {"type": "theme", "title": "汽車傳動零件營收（新台幣百萬元）× 情境 A／B／C 與營業利益率（情境 B）：FY2026–FY2032", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：", f"@PL!A{B['auto']}"], "y": pl("auto", s, "F"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "長條＝三情境的汽車傳動零件營收，是營收主體；折線＝情境 B 營業利益率（右軸），由毛利率回復路徑決定。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"] for f, fm in SCNF]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "營收推導（情境 B；新台幣百萬元）：業務與子列 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['auto']}-{B['gr']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n0"] * len(STD[3:]), "row_fmt": {str(B["gr"]): {c: "p1" for c in STD[3:]}}}},
    {"type": "table", "caption": "機器人減速機推導（情境 B）：共用零組件線的全球諧波減速機市場 × 和大份額 × 匯率", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rows": [[f"@PL!A{B['hmkt']}"] + [f"@PL!{c}{B['hmkt']}|n0" for c in STD[3:]], [f"@PL!A{B['robot']}"] + [f"@PL!{c}{B['robot']}|n0" for c in STD[3:]],
              [f"@PL!A{B['pai']}"] + [f"@PL!{c}{B['pai']}|p1" for c in STD[3:]]]},
    {"type": "table", "collapse": True, "summary": "展開：線模型的諧波減速機市場情境（高／基準／低，對應情境 A／B／C）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f'hmkt_fy{y}_scn')}", f"@In!D{inr(f'hmkt_fy{y}_scn')}|n0", f"@In!E{inr(f'hmkt_fy{y}_scn')}|n0", f"@In!F{inr(f'hmkt_fy{y}_scn')}|n0"] for y in range(26, 33)]},
    {"type": "h3", "text": "一、汽車傳動零件、其他既有業務與當年度錨點"},
    ptab("有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）",
         (("q4_adj", "p0"), ("gm_q4", "p1"), ("opx_q4", "p1"), ("mix_auto", "p0"), ("aut_adj", "p0"), ("autg_fy27_B", "p0"), ("autg_fy28_B", "p0"), ("autg_mid_B", "p0"), ("autg_lt_B", "p0"),
          ("othg_nr_B", "p0"), ("othg_mid_B", "p0"), ("othg_lt_B", "p0"), ("fx", "n2"))),
    {"type": "h3", "text": "二、機器人減速機（命題子列）"},
    ptab("有敏感度區間的參數", (("rshr_B", "p1"), ("rbt_on", "n0"))),
    {"type": "h3", "text": "三、利潤結構與全公司（現金流、資產負債、折現、同業倍數）"},
    ptab("有敏感度區間的參數", (("gm_fy27_B", "p1"), ("gm_fy30_B", "p1"), ("gm_adj", "p1"), ("opx_fy27", "p1"), ("opx_r", "p1"), ("opx_opt", "p1"), ("rbt_ramp", "p0"), ("nonop_x", "n0"), ("tax_w", "p1"), ("payout", "p0"), ("da_est", "n0"), ("cx_est", "n0"),
                             ("da_k", "n3"), ("fc_cx", "p1"), ("fc_cx_lt", "p1"), ("fc_wc", "p0"), ("fcf_q3", "n0"), ("beta", "n3"), ("erp", "p1"), ("kd", "p2"),
                             ("g_adj", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("w_dcf", "p0"), ("w_pb", "p0"), ("pb_med", "n2"), ("evs_med", "n2"))),
    {"type": "table", "collapse": True, "summary": "展開：固定輸入（實績、資產負債、股數）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag"] for k in ["oct_rev", "cash_base", "debt_base", "nd_v", "debt_w", "nci_v", "eq_q3", "sh_v"]]}]}

RE = wb["對帳"]
RC_END = find(RC, "機器人減速機營收 FY2030", exact=False)
recon = {"id": "recon", "title": "對帳：公司說法、資料商與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{RC_END}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "n2", "n2", ""],
                "row_fmt": {str(find(RC, "FY2026 營收年增率")): {c: "p1" for c in "BCD"}, str(find(RC, "FY2026 第 4 季隱含營業利益率", exact=False)): {c: "p1" for c in "BCD"},
                            str(find(RC, "FY2026 營收（", exact=False)): {c: "n0" for c in "BCD"}, str(find(RC, "FY2027 汽車傳動零件營收增量", exact=False)): {c: "n0" for c in "BCD"},
                            str(RC_END): {c: "n0" for c in "BCD"}}}},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（共用零組件、人形、智慧車）與實體 AI 比重", "head": [f"@對帳!{c}2" for c in "ABCGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE.max_row}", "cols": ["A", "B", "C", "G", "I"], "fmts": ["", "", "", "tag", ""]}}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價、利率與倍數的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n2"), ("fx", "n3"), ("rf", "p2"), ("pb_self", "n2"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未取得」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：標為「未取得」的項目", "sheets": {"Hist": ["A", "E"], "對帳": ["A", "C"]}, "empty": "沒有標為未取得的項目。"}]}

cfg = {"company": "和大工業 Hota Industrial", "ticker": "1536.TW", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "本業（燃油車與電動車的傳動齒輪）能否把毛利率拉回、在高負債下撐過虧損期，支撐現價；人形機器人減速機（實體 AI）對結論有多重要",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：電動車新專案放量、毛利率回到過去高點）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（保守：需求轉弱、毛利率停在低檔）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}

# ---- 不得引用目標價儲存格（台股） ----
FORBID = set()
for k in ("dcfr", "pb", "evs", "cu", "ca", "tps"): FORBID |= {f"Val!{c}{VR[k]}" for c in "BCDE"}
for k in ("tp", "dcf", "cmp", "bnd", "w9t"): FORBID.add(f"Val!B{VR[k]}")
for k in ("eq", "psv", "d12", "alt"):
    t = D.cell(DBR[k], 1).value
    FORBID |= {f"DCF!B{find(D, t, s0)}" for s0 in (DA, DB, DC)}
FORBID |= {f"Sens!{c}{r}" for c in "DF" for r in range(SH, SE.max_row + 1)} | {"Sens!B2", "Sens!D2"}
FORBID |= {f"README!A{r}" for r in range(1, RD.max_row + 1) if re.search(r"目標價 [\d,.]+ 元|DCF [\d,.]+、|升一級／降一級）", str(RD.cell(r, 1).value))}
txt = json.dumps(cfg, ensure_ascii=False)
refs = set()
for m in re.finditer(r'"@([^"|]+)', txt):
    for part in m.group(1).split(","):
        sh, _, co = part.partition("!")
        if ":" in co:
            a, b = co.split(":")
            ca, ra = re.match(r"([A-Z]+)(\d+)", a).groups(); cb, rb = re.match(r"([A-Z]+)(\d+)", b).groups()
            for rr in range(int(ra), int(rb) + 1):
                for cc in range(ci(ca), ci(cb) + 1): refs.add(f"{sh}!{gl(cc)}{rr}")
        else:
            refs.add(f"{sh}!{co}")
for sec_ in cfg["sections"]:
    for b_ in sec_["blocks"]:
        rg = b_.get("rowgen")
        if rg:
            a, _, z = rg["rows"].partition("-")
            refs |= {f"{rg['sheet']}!{c}{r}" for c in rg["cols"] for r in range(int(a), int(z or a) + 1)}
        if b_.get("type") == "tornado":
            refs |= {f"Sens!{b_['value_col']}{r}" for r in map(int, b_["rows"].split(","))}
bad = sorted(refs & FORBID)
assert not bad, f"html.json 引用了目標價儲存格：{bad}"
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X, f"引用 {len(refs)} 格；目標價儲存格 0 格")
