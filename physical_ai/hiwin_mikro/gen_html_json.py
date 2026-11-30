# 產生 physical_ai/hiwin_mikro/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 以 physical_ai/bizlink/gen_html_json.py 為範本（同一 xlsx 版型：README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 台股模型對外不公開目標價：本頁不引用任何目標價儲存格（Val 的 DCF／Comparable／情境／加權目標價、賣方平均目標價、翻轉價、隱含本益比，
# DCF 頁股權價值與每股價值，Sens 的目標價欄與快照基準值，Recon 的目標價對照列，In 頁賣方目標價，README 含目標價的列）；結尾以 FORBID 檢查。
# 用法：python3 physical_ai/hiwin_mikro/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/hiwin_mikro/html.json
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


LABS = {"plat": "營收：微米與奈米級定位系統（產品別）", "core": "營收：元件核心（精密運動及控制元件子列；工業循環）",
        "joint": "營收：機器人關節元件（精密運動及控制元件子列；命題模組）", "pmc": "營收：精密運動及控制元件（產品別）", "oth": "營收：其他（產品別）",
        "rev": "營收（合併）", "chk1": "檢查：產品別合計 − 合併營收", "chk2": "檢查：子列合計 − 精密運動及控制元件", "gr": "營收年增率", "cogs": "營業成本", "gp": "毛利",
        "gm": "毛利率", "opex": "營業費用（推銷、管理、研發）", "opr": "營業費用率", "op": "營業利益", "opm": "營業利益率", "fin": "業外：業外收支淨額（其他收入淨額）",
        "pbt": "稅前利益", "tax": "所得稅", "nit": "稅後淨利（含非控制權益）", "mi": "非控制權益淨利", "ni": "稅後淨利（歸屬母公司）", "nim": "淨利率",
        "sh": "股數（百萬股）", "eps": "EPS（基本，元）", "nig": "淨利年增率", "da": "折舊攤銷", "cx": "資本支出", "dwc": "營運資金增加",
        "fcff": "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "div": "股利（當年發放）", "fcfad": "自由現金流扣股利（收支關卡用）",
        "jm": "參考：線 6 無框力矩馬達＋伺服驅動市場（百萬美元）", "jsh": "參考：機器人關節元件占合併營收", "psh": "參考：定位系統占合併營收"}
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = dict(hdr=h + 1, **{k: find(P, t, h) for k, t in LABS.items()})
B = PR["B"]
YC = "CDEFGHIJKL"   # PL：C＝FY2023 … L＝FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VR = {k: find(V, t) for k, t in dict(dcfr="DCF 情境價值推到目標時點", ca="Comparable（相對倍數調整後，進加權）", tp="加權目標價（元）",
                                       dcf="DCF 目標價（情境加權）", cmp="Comparable 目標價（情境加權，進加權）", px="現價（In 頁 px）", up="上檔空間", rt="估值評等（只看上檔空間）",
                                       vg="入不敷出判定用：情境 B 合計", gj="入不敷出判定", rec="投資建議", dist="距最近級距邊界（百分點）", bnd="翻轉目標價：升一級／降一級",
                                       a1="上檔三段歸因：DCF 貢獻", a2="上檔三段歸因：未調整 Comparable 貢獻", a3="上檔三段歸因：相對倍數調整貢獻",
                                       pd2="期間：持有（股價日 → 目標價時點，年）", wk="WACC／ke／g／RONIC", pe1="現價 ÷ 情境 B FY2027 EPS",
                                       tvs="DCF 終值占 EV（情境 B）", plat26="定位系統占 FY2026 合併營收", plat30="定位系統占情境 B FY2030 合併營收").items()}
for k, t in dict(cu="Comparable（未調整）", tps="各情境目標價", cons="市場共識目標價", gate="收支關卡：", pd1="期間：模型折現", pe="隱含前瞻 P/E",
                 pe0="現價 ÷ FY2026E EPS", perel="現價 ÷ 情境 B FY2027 EPS，相對", pb="現價 ÷ 每股淨值", ncps="每股淨現金與投資",
                 pai0="實體 AI 相關（機器人關節元件子列）占 FY2026", pai30="實體 AI 相關（機器人關節元件子列）占情境 B FY2030", paiv="實體 AI 相關占估值比重",
                 sg1="同業子群中位數（純展示）：線性", sg2="同業子群中位數（純展示）：FA").items():
    VR[k] = find(V, t, exact=False)
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")

DB = find(D, "情境 B（基準）")
DK = {k: find(D, t, exact=False) for k, t in dict(ke="ke（股權成本）", e="股權市值 E", dd="負債 D", kd="稅後 kd", wacc="WACC", g="永續成長率 g", ronic="RONIC",
                                                    nc="淨現金與投資（2026-06-30）＝").items()}
DT = dict(pvx="明確期現值合計", tv="終值（FY2032 年底）", pvtv="終值現值", ev="企業價值 EV", eq="股權價值（歸屬母公司）", psv="每股價值（評價日）",
          d12="DCF 情境價值推到目標時點", tvsh="終值占 EV", alt="終值替代法", stub="＋Stub 期 FCFF", mi="− 非控制權益")
DBR = {k: find(D, t, DB, exact=False) for k, t in DT.items()}
DA, DC = find(D, "情境 A（樂觀）"), find(D, "情境 C（保守）")
def dsc(k):
    t = D.cell(DBR[k], 1).value
    return [f"@DCF!B{find(D, t, DA)}", f"@DCF!B{DBR[k]}", f"@DCF!B{find(D, t, DC)}"]

# ---------------- 敏感度（只引用相對基準百分比，不引用目標價欄） ----------------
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
sens_blocks = [main_tor("低", lo), main_tor("高", hi),
               {"type": "note", "parts": ["一次動一個輸入（敏感度低／高），整本重算（LibreOffice 批次重算每一案例）；結果為常數快照。本頁只列相對基準的百分比與估值評等，不列目標價（台股）。"]},
               {"type": "kv", "items": [["@Sens!A4", "@Sens!D4"]]}]
if oth:
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、機器人關節命題歸零、終值替代法", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in small(rs) if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True,
                                summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（相對基準與估值評等）",
                    "head": [f"@Sens!{c}{SH}" for c in "ABEGH"],
                    "rowgen": {"sheet": "Sens", "rows": f"{SH + 1}-{s_end}", "cols": ["A", "B", "E", "G", "H"], "fmts": ["", "", "sp1", "sp1", ""]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['up']}", vv("up", "B", "sp1"), ["估值評等 ", vv("rt")]],
                  [il("px"), iv("px", "n1"), ["股價基準日 ", iv("px_date")]],
                  [f"@Val!A{VR['vg']}", vv("vg", "B", "n0"), ["百萬元，收支關卡", vv("gj")]]],
        "note": ["上檔空間 ", vv("up", "B", "sp1"), "，距最近評等級距邊界 ", vv("dist", "B", "n1"), " 個百分點；只看保守情境時估值評等為", f"@Sens!H{find(SE, '只看情境 C', exact=False)}",
                 "，只看樂觀情境時為", f"@Sens!H{find(SE, '只看情境 A', exact=False)}", "，結論不穩健。估值主要由半導體設備用定位系統決定；機器人關節（實體 AI）情境 B FY2030 只占營收 ",
                 vv("pai30", "B", "p1"), "。台股模型不公開目標價，本頁只列投資建議與上檔空間。"]}

QR = {k: find(Q, t, exact=False) for k, t in dict(plat="微米與奈米級定位系統 營收", pmc="精密運動及控制元件 營收", rev="合併營收", psh="定位系統占合併營收",
                                                    pg="定位系統營收年增").items()}
thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "合併營收依產品別堆疊（新台幣百萬元）與定位系統占營收：FY2026–FY2032（情境 B）", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("plat", "#0b7a80"), ("core", "#6fa8dc"), ("joint", "#b4472f"), ("oth", "#c29a2b"))],
     "lines": [{"name": [f"@PL!A{B['psh']}"], "y": pl("psh", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝定位系統、元件核心、機器人關節元件（命題子列）與其他，合計等於合併營收；折線＝定位系統占合併營收（右軸）。產品別為公司法說的分類，年度金額以揭露占比推得；機器人關節為模型命題，公司未揭露相關營收。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：定位系統 FY2027 年增（情境 B ", iv("gpln_B", "p0"), "）、FY2027 起毛利率（情境 B ", iv("gmr_B", "p1"), "）、營業費用彈性（", iv("opex_el", "n2"),
         "）、同業前瞻本益比中位數（", iv("pe_med", "n1"), " 倍）。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8", " ", "@README!A9"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：上檔空間 ", vv("up", "B", "sp1"), "（DCF 貢獻 ", vv("a1", "B", "sp1"), "、Comparable 貢獻 ", vv("a2", "B", "sp1"), "），投資建議", vv("rec"), "；距評等邊界 ", vv("dist", "B", "n1"),
         " 個百分點。"],
        ["本益比：現價是模型 FY2026 每股盈餘的 ", vv("pe0", "B", "x1"), "、FY2027 的 ", vv("pe1", "B", "x1"), "，同業前瞻本益比中位數 ", iv("pe_med", "n1"), " 倍；股價淨值比 ", vv("pb", "B", "x1"), "。"],
        ["財報：第三季營收 ", f"@Q!C{QR['rev']}|n0", " 百萬元、毛利率 ", iv("gm_3q", "p1"), "；定位系統占營收 ", f"@Q!C{QR['psh']}|p0", "，年增 ", f"@Q!C{QR['pg']}|p0", "（半導體量測、先進封裝與矽光子檢測設備）。"],
        ["實體 AI：機器人關節元件 FY2026 占營收 ", vv("pai0", "B", "p1"), "，情境 B FY2030 占 ", vv("pai30", "B", "p1"), "、占估值約 ", vv("paiv", "B", "p1"), "；公司未揭露機器人營收或訂單，結論不靠實體 AI。"]]},
    {"type": "h3", "text": "失效條件與範圍"},
    {"type": "note", "parts": ["@README!A6"]},
    {"type": "note", "parts": ["@README!A7"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "compare", "title": "上檔空間與歸因，以及現價對每股盈餘的倍數（本模型目標價依台股規則不公開；現價見頁首）",
     "groups": [{"name": "上檔空間與歸因", "fmt": "sp1", "items": [{"name": "加權上檔空間", "v": vv("up")}, {"name": "DCF 貢獻", "v": vv("a1")}, {"name": "Comparable 貢獻", "v": vv("a2")}]},
                {"name": "本益比（倍）", "fmt": "n1", "items": [{"name": "現價 ÷ 模型 FY2026 每股盈餘", "v": vv("pe0")}, {"name": "現價 ÷ 模型 FY2027 每股盈餘", "v": vv("pe1")},
                                                         {"name": "同業前瞻本益比中位數", "v": iv("pe_med"), "ref": True}, {"name": "子群中位數：線性與運動控制", "v": vv("sg1"), "ref": True},
                                                         {"name": "子群中位數：FA 元件與量測", "v": vv("sg2"), "ref": True}]}],
     "caption": "左組：加權上檔空間與 DCF、Comparable 兩段貢獻（相對倍數未調整，貢獻為零；兩段合計等於上檔空間）。右組：現價對模型每股盈餘的倍數；灰色為同業（同業倍數的分母是本專案各同業模型的情境 B 每股盈餘）。"},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("px", "n1"), ("up", "sp1"), ("rt", ""), ("vg", "n0"), ("gj", ""), ("rec", ""), ("dist", "n1"))]},
    {"type": "note", "parts": ["@README!A9", "。同業倍數的分子為股價基準日收盤，分母為本專案各同業模型的情境 B FY2027 每股盈餘（同口徑，非賣方共識）。"]},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "DCF 彙總（新台幣百萬元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n0"), ("pvtv", "n0"), ("ev", "n0"), ("mi", "n0"), ("tvsh", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：折現率組成、淨現金與股數", "head": ["項目", "數值"],
     "rows": [[il(k), iv(k, f)] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("kd", "p2"), ("sh_v", "n1"), ("cash_v", "n0"), ("sti_v", "n0"), ("debt_v", "n0"), ("lti_v", "n0"), ("inv_k", "p0"))]
             + [[f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n0"], [f"@DCF!A{DK['nc']}", f"@DCF!B{DK['nc']}|n0"], [f"@DCF!A{DBR['stub']}", f"@DCF!B{DBR['stub']}|n0"]]},
    {"type": "table", "caption": "上檔歸因、倍數與實體 AI 比重", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("pd2", "n2"), ("pe0", "x1"), ("pe1", "x1"), ("perel", "n2"), ("pb", "x1"), ("ncps", "n2"),
                                                            ("wk", ""), ("tvs", "p1"), ("pai0", "p1"), ("pai30", "p1"), ("paiv", "p1"), ("plat26", "p0"), ("plat30", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：同業前瞻本益比與中位數（分母為本專案各同業模型情境 B FY2027 每股盈餘）", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}")] for k in ("pe_hiwin", "pe_thk", "pe_yask", "pe_inov", "pe_fanuc", "pe_smc", "pe_keyence", "pe_nab", "pe_med")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與評等規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_dcf", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n2"), ("t_tgt", "n2"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使上檔空間為零（模型價值等於現價）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到（例如只動情境 B，樂觀與保守情境不動）。"]},
    {"type": "table", "caption": "反解（整本重算；批次格點加線性內插，常數為建置時結果）", "head": [f"@Recon!{c}{RV0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "opex", "opr", "op", "opm", "fin", "pbt", "tax", "nit", "mi", "ni", "nim", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opr", "opm", "nim", "nig"}
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（新台幣百萬元）× 情境 A／B／C 與營業利益率（情境 B）：FY2024–FY2032", "x": f"@PL!D{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s, "D"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B", "D"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 營業利益率（右軸）。FY2024–FY2025 為實績，FY2026 為前三季與十月實績加十一、十二月模型（三情境相同），分化從 FY2027 開始。"},
    {"type": "note", "parts": ["會計口徑：IFRS（台灣上市櫃公司申報口徑，即當地 GAAP）；本模型沒有 Non-GAAP 調整指標，估值的每股盈餘與現金流都用同一口徑。FY2026 的稅前利益、所得稅與業外為反推（前三季只取得營業利益、稅後淨利率與歸屬母公司淨利）。"]},
    {"type": "table", "caption": "標準損益表（IFRS；新台幣百萬元，EPS 為元）：FY2023–FY2025 實績、FY2026 前三季實績加第四季模型、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + ("p1" if k in PCT else "n2" if k in ("eps",) else "n1" if k == "sh" else "n0") for c in STD] for k in STDROWS]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（新台幣百萬元）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（新台幣百萬元）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "毛利率", "fmt": "p1", "rows": {s: pl("gm", s, "F") for s in "ABC"}},
                 {"name": "每股盈餘（元）", "fmt": "n2", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣股利（新台幣百萬元；收支關卡用）", "fmt": "n0", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流（新台幣百萬元）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['fcfad']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n0"] * len(STD[3:])}}]}

def ptab(cap, keys):
    return {"type": "table", "caption": cap, "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]}

SCNF = [("gpln", "p0"), ("gplm", "p0"), ("gpll", "p0"), ("gcpn", "p0"), ("gcpm", "p0"), ("gcpl", "p0"), ("rshare", "p2"), ("gmr", "p1")]
drivers = {"id": "drivers", "title": "驅動因子：定位系統、元件核心與機器人關節命題 → 合併營收與利潤", "blocks": [
    {"type": "theme", "title": "定位系統營收（新台幣百萬元）× 情境 A／B／C 與毛利率（情境 B）：FY2026–FY2032", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：", f"@PL!A{B['plat']}"], "y": pl("plat", s, "F"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['gm']}", "（情境 B）"], "y": pl("gm", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "長條＝三情境的定位系統營收（半導體量測、先進封裝與矽光子檢測設備用），是評等的主要驅動；折線＝情境 B 毛利率（右軸）。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"] for f, fm in SCNF]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "營收推導（情境 B；新台幣百萬元）：產品別與子列 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['plat']}-{B['gr']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n0"] * len(STD[3:]), "row_fmt": {str(B["gr"]): {c: "p1" for c in STD[3:]}}}},
    {"type": "table", "caption": "機器人關節元件推導（情境 B）：共用零組件線市場 × 匯率 × 可及比例 × 份額", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[4:]],
     "rows": [[f"@PL!A{B['jm']}"] + [f"@PL!{c}{B['jm']}|n0" for c in STD[4:]], [f"@PL!A{B['joint']}"] + [f"@PL!{c}{B['joint']}|n0" for c in STD[4:]],
              [f"@PL!A{B['jsh']}"] + [f"@PL!{c}{B['jsh']}|p1" for c in STD[4:]]]},
    {"type": "table", "collapse": True, "summary": "展開：共用零組件線的無框力矩馬達＋伺服驅動市場情境（百萬美元；高／基準／低對應情境 A／B／C）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f'jmkt_fy{y}_scn')}", f"@In!D{inr(f'jmkt_fy{y}_scn')}|n0", f"@In!E{inr(f'jmkt_fy{y}_scn')}|n0", f"@In!F{inr(f'jmkt_fy{y}_scn')}|n0"] for y in range(27, 33)]},
    {"type": "h3", "text": "一、當年度錨點（前三季與十月實績、第四季假設）"},
    ptab("有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）",
         (("qtr_adj", "p0"), ("gm_qtr4", "p1"), ("opex_qadj", "p0"), ("tax_fy26", "p1"), ("mix_plat", "p0"), ("da_fy26", "n0"), ("capex_fy26", "n0"))),
    {"type": "h3", "text": "二、定位系統與元件核心"},
    ptab("有敏感度區間的參數", (("gpln_B", "p0"), ("gplm_B", "p0"), ("gpll_B", "p0"), ("gcpn_B", "p0"), ("gcpm_B", "p0"), ("gcpl_B", "p0"), ("g_oth", "p0"))),
    {"type": "h3", "text": "三、機器人關節元件（命題模組）"},
    ptab("有敏感度區間的參數", (("acc_k", "p0"), ("rshare_B", "p2"))),
    {"type": "h3", "text": "四、利潤結構與全公司（現金流、折現、估值權重）"},
    ptab("有敏感度區間的參數", (("gmr_B", "p1"), ("opex_el", "n2"), ("nonop", "n0"), ("tax_w", "p1"), ("mi_r", "p1"), ("fc_da", "p1"), ("capex_fy27", "n0"), ("fc_cx", "p1"),
                             ("fc_wc", "p0"), ("pay_r", "p0"), ("inv_k", "p0"), ("beta", "n3"), ("erp", "p1"), ("g_cap", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("w_dcf", "p0"), ("pe_med", "n2"))),
    {"type": "table", "collapse": True, "summary": "展開：固定輸入（實績、資產負債、匯率與利率）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n3" if k in ("gm_3q", "gm_9m", "nim_9m", "mix_oth", "rf", "crp", "kd") else "n2"), f"@In!G{inr(k)}|tag"]
              for k in ["rev_9m", "rev_oct", "rev_3q", "gm_3q", "op_3q", "gm_9m", "op_9m", "nim_9m", "ni_9m", "eps_9m", "divd_fy26", "mix_oth", "fx_usd",
                        "sh_v", "cash_v", "sti_v", "debt_v", "lti_v", "eq_bv", "rf", "crp", "kd"]]}]}

RE = wb["對帳"]
RC_END = find(RC, "加權目標價 vs", exact=False) - 1   # 目標價對照列不放 HTML
recon = {"id": "recon", "title": "對帳：公司說法、市場預期與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{RC_END}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n0", "n0", "n0", ""],
                "row_fmt": {str(find(RC, t, exact=False)): {c: f for c in "BCD"} for t, f in (("FY2026 毛利率", "p2"), ("第四季毛利率", "p1"), ("FY2027 毛利率", "p1"), ("FY2027 EPS", "n2"))}}},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（共用零組件線）與實體 AI 比重", "head": [f"@對帳!{c}2" for c in "ABCGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE.max_row}", "cols": ["A", "B", "C", "G", "I"], "fmts": ["", "", "", "tag", ""],
                "row_fmt": {str(r): {"C": "p1"} for r in range(3, RE.max_row + 1) if isinstance(RE.cell(r, 3).value, (int, float))}}}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價、匯率、利率與倍數的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n1"), ("fx_usd", "n3"), ("rf", "p2"), ("pe_med", "n2"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未取得」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：標為「未取得」的項目", "sheets": {"Hist": ["A", "F"], "對帳": ["A", "I"]}, "empty": "沒有標為未取得的項目。"}]}

cfg = {"company": "大銀微系統 Hiwin Mikrosystem", "ticker": "4576.TW", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "半導體量測、先進封裝與矽光子檢測設備用定位平台的成長與四成毛利率，能否支持高於現價的價值；機器人關節馬達與驅動（實體 AI）對結論有多重要",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：定位系統延續高成長、毛利率維持高檔、機器人關節取得小份額）"}, {"key": "B", "name": "情境 B（基準）"},
                     {"key": "C", "name": "情境 C（保守：半導體設備循環下行、毛利率回到前一年水準、機器人關節無營收）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}

# ---- 不得引用目標價儲存格（台股） ----
FORBID = set()
for k in ("dcfr", "cu", "ca", "tps"): FORBID |= {f"Val!{c}{VR[k]}" for c in "BCDE"}
for k in ("tp", "dcf", "cmp", "cons", "bnd", "pe"): FORBID.add(f"Val!B{VR[k]}")
for k in ("eq", "psv", "d12", "alt"):
    t = D.cell(DBR[k], 1).value
    FORBID |= {f"DCF!B{find(D, t, s0)}" for s0 in (DA, DB, DC)}
FORBID |= {f"Sens!{c}{r}" for c in "DF" for r in range(SH, SE.max_row + 1)} | {"Sens!B2", "Sens!D2"}
FORBID |= {f"Recon!{c}{RC_END + 1}" for c in "ABCDE"}
FORBID |= {f"In!{c}{inr(k)}" for k in ("cons_tp", "cons_pe") for c in "DEFHI"}
FORBID |= {f"README!A{r}" for r in range(1, RD.max_row + 1) if re.search(r"目標價 [\d,]+(\.\d+)? 元|DCF [\d,]+(\.\d+)?、|升一級／降一級）", str(RD.cell(r, 1).value))}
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
# 被引用的文字格不得含目標價字樣的數字（例如「目標價 129.8 元」）
leak = [r for r in sorted(refs) if re.search(r"目標價\s*[\d,]+(\.\d+)?\s*元", str(wb[r.split("!")[0]][r.split("!")[1]].value or ""))]
assert not leak, f"引用的文字格含目標價數字：{leak}"
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X, f"引用 {len(refs)} 格；目標價儲存格 0 格")
