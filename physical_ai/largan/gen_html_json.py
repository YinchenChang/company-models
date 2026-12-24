# 產生 physical_ai/largan/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 台股模型對外不公開目標價：本頁不引用任何目標價儲存格（Val 的 DCF／Comparable／情境／加權目標價與翻轉價、隱含本益比，
# DCF 頁股權價值與每股價值，Sens 的目標價欄與快照基準值，README 含目標價的列），也不放賣方目標價；結尾以 FORBID 檢查。
# 用法：python3 physical_ai/largan/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/largan/html.json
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


LABS = {"core": "光學產品：手機與既有光學鏡頭（子列）", "fau": "光學產品：CPO 光纖陣列 FA／FAU（命題子列）", "cam": "光學產品：機器人與 Robotaxi 相機鏡頭（實體 AI 命題子列）",
        "seg": "營收：光學產品（單一應報導部門）", "rev": "營收（合併）", "chk1": "檢查：分部合計 − 合併營收（應為 0）", "chk2": "檢查：子列合計 − 光學產品分部（應為 0）",
        "gr": "營收年增率", "cogs": "營業成本", "gp": "毛利", "gm": "毛利率", "opex": "營業費用", "opr": "營業費用率", "op": "營業利益", "opm": "營業利益率", "fin": "業外收支淨額",
        "pbt": "稅前利益", "tax": "所得稅", "nip": "本期稅後淨利（合併，含少數股東）", "mi": "少數股東損益", "ni": "稅後淨利（歸屬母公司）", "nim": "淨利率",
        "sh": "加權平均股數（百萬股）", "eps": "EPS（基本，元）", "nig": "淨利年增率", "pai": "實體 AI 子列（機器人與 Robotaxi 相機鏡頭）占合併營收", "pfau": "CPO 光纖陣列子列占合併營收",
        "da": "折舊與攤銷", "cx": "資本支出", "dwc": "營運資金增加", "fcff": "FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加）", "div": "發放現金股利",
        "fcfad": "自由現金流扣稅後業外與股利（收支關卡用）", "camm": "參考：機器人與 Robotaxi 相機模組市場（百萬美元；線 6）"}
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = dict(hdr=h + 1, **{k: find(P, t, h) for k, t in LABS.items()})
B = PR["B"]
YC = "CDEFGHIJKL"   # PL：C＝FY2023 … L＝FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VR = {k: find(V, t) for k, t in dict(dcfr="DCF 情境價值推到 12 個月後", ca="Comparable（相對倍數調整後，進加權）", tps="各情境目標價（DCF 權重 × DCF ＋ 其餘 × Comparable）", tp="加權目標價（元）",
                                       dcf="DCF 目標價（情境加權）", cmp="Comparable 目標價（情境加權，進加權）", px="現價（In 頁股價）", up="上檔空間", rt="估值評等（只看上檔空間）",
                                       vg="入不敷出判定用：情境 B 合計", gj="入不敷出判定", rec="投資建議", dist="距最近級距邊界（百分點）", bnd="翻轉目標價：升一級／降一級",
                                       a1="上檔三段歸因：DCF 貢獻", a2="上檔三段歸因：未調整 Comparable 貢獻", a3="上檔三段歸因：相對倍數調整貢獻",
                                       pd2="期間：持有（股價日 → 目標價時點，年）", wk="WACC／ke／g／RONIC", pe="隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS",
                                       pe1="現價 ÷ 情境 B FY2027 EPS", pe0="現價 ÷ 情境 B FY2026 EPS", pec="現價 ÷ 賣方 FY2027 EPS 預估（高盛）",
                                       pai="實體 AI 子列（機器人與 Robotaxi 相機鏡頭）占 FY2030 合併營收（情境 B）", paiv="實體 AI 子列占估值比重（以 FY2030 營收占比代；情境 B）",
                                       fau="CPO 光纖陣列子列占 FY2030 合併營收（情境 B）", core="手機與既有光學鏡頭占 FY2027 合併營收（情境 B）", tvs="終值占企業價值（情境 B）",
                                       ncs="淨現金與長期投資（扣少數股東權益）占 DCF 股權價值（情境 B）").items()}
VR["cu"] = find(V, "Comparable（未調整）", exact=False)
VR["gate"] = find(V, "收支關卡：", exact=False)
VR["evs"] = find(V, "現價隱含 EV／NOPAT", exact=False)
VR["pe2"] = find(V, "大立光現行前瞻 P/E", exact=False)
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")

DB = find(D, "情境 B（基準）")
DK = {k: find(D, t) for k, t in dict(ke="ke（股權成本）", e="股權市值 E（新台幣百萬元）", dd="負債 D（租賃負債；無銀行借款）", kd="稅後 kd", wacc="WACC", g="永續成長率 g＝MIN(上限, 無風險利率)＋加減", ronic="RONIC",
                                       nc="淨現金（現金與短期投資 − 租賃負債；2026-09-30）").items()}
DT = dict(pvx="明確期現值合計", tv="終值（FY2032 年底）", pvtv="終值現值", ev="企業價值 EV", eq="股權價值", psv="每股價值（評價日）",
          d12="DCF 情境價值推到 12 個月後（×(1＋ke)^t − 期間股利）", tvsh="終值占 EV", alt="終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到 12 個月後）", stub="＋Stub 期 FCFF（FY2026 FCFF × Stub 比例）",
          lti="＋長期投資 × 計入比例 − 少數股東權益帳面值", ncs="淨現金與長期投資（扣少數股東權益）占股權價值")
DBR = {k: find(D, t, DB) for k, t in DT.items()}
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
               {"type": "note", "parts": ["@Sens!A1", "。本頁只列相對基準的百分比與估值評等，不列目標價（台股）。"]},
               {"type": "kv", "items": [["@Sens!A4", "@Sens!D4"]]}]
if oth:
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、終值替代法", rows=",".join(map(str, oth))))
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

FAU0 = next(r for r in range(1, RC.max_row + 1) if RC.cell(r, 2).value == "fau_k" and str(RC.cell(r, 1).value).startswith("目標價＝現價"))
hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['up']}", vv("up", "B", "sp1"), ["估值評等 ", vv("rt")]],
                  [il("px"), iv("px", "n0"), ["股價基準日 ", iv("px_date")]],
                  [f"@Val!A{VR['vg']}", vv("vg", "B", "n0"), ["百萬元，收支關卡", vv("gj")]]],
        "note": ["上檔空間 ", vv("up", "B", "sp1"), "，距最近評等級距邊界 ", vv("dist", "B", "n1"), " 個百分點；只看樂觀情境時估值評等為", f"@Sens!H{find(SE, '只看情境 A')}",
                 "。現價是模型下一年度每股盈餘的 ", vv("pe1", "B", "x1"), " 倍；要支撐現價，光通訊新業務規模須為基準假設的 ", f"@Recon!C{FAU0}|n1",
                 " 倍。機器人與自駕鏡頭（實體 AI）營收未揭露、比重近乎為零。台股模型不公開目標價。"]}

QR = {k: find(Q, t, exact=False) for k, t in dict(rev="合併營收", gm="毛利率", op="營業利益", opm="營業利益率", ni="稅後淨利", eps="基本 EPS").items()}
thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "合併營收依子列堆疊（新台幣百萬元）與 CPO 光纖陣列占營收：FY2026–FY2032（情境 B）", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("core", "#0b7a80"), ("fau", "#c29a2b"), ("cam", "#b4472f"))],
     "lines": [{"name": [f"@PL!A{B['pfau']}"], "y": pl("pfau", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝單一部門光學產品的三條子列（手機與既有鏡頭、CPO 光纖陣列、機器人與 Robotaxi 相機鏡頭），合計等於合併營收；實體 AI 子列太小，圖上幾乎看不見。折線＝CPO 光纖陣列占合併營收（右軸）。這是模型輸出，非獨立證據。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：手機鏡頭 FY2027 毛利率（情境 B ", iv("gm_fy27_B", "p1"), "）、手機鏡頭 FY2027 年增（", iv("core_fy27_B", "p0"), "）、CPO 光纖陣列 FY2030 營收（", iv("fau_fy30_B", "n0"),
         " 百萬元）、同業前瞻 EV／NOPAT 中位數（", iv("ev_med", "n1"), " 倍）。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8", " ", "@README!A9"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：上檔空間 ", vv("up", "B", "sp1"), "（DCF 貢獻 ", vv("a1", "B", "sp1"), "、Comparable 貢獻 ", vv("a2", "B", "sp1"), "），投資建議", vv("rec"), "；距評等邊界 ", vv("dist", "B", "n1"),
         " 個百分點。"],
        ["本益比：現價是模型 FY2026 每股盈餘的 ", vv("pe0", "B", "x1"), "、FY2027 的 ", vv("pe1", "B", "x1"), "，是賣方 FY2027 預估的 ", vv("pec", "B", "x1"), "。扣掉淨現金後，現價是模型 FY2027 稅後營業利益的 ", vv("evs", "B", "x1"), "，同業前瞻 EV／NOPAT 中位數 ", iv("ev_med", "n1"), " 倍。"],
        ["財報：最近一季營收 ", f"@Q!E{QR['rev']}|n0", " 百萬元、毛利率 ", f"@Q!E{QR['gm']}|p1", "（前一季 ", f"@Q!D{QR['gm']}|p1", "）、每股盈餘 ", f"@Q!E{QR['eps']}|n2", " 元；公司稱明年價格已談定，成本轉嫁最快兩年後。"],
        ["淨現金：淨現金與長期投資（扣少數股東權益）約占 DCF 股權價值的 ", vv("ncs", "B", "p0"), "，是價值底部的一大塊；光通訊新業務情境 B FY2030 占營收 ", vv("fau", "B", "p1"), "。"],
        "@README!A11"]},
    {"type": "note", "parts": ["@README!A10"]},
    {"type": "h3", "text": "失效條件與範圍"},
    {"type": "note", "parts": ["@README!A6"]},
    {"type": "note", "parts": ["@README!A7"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "compare", "title": "上檔空間與歸因，以及現價對每股盈餘的倍數（本模型目標價依台股規則不公開；現價見頁首）",
     "groups": [{"name": "上檔空間與歸因", "fmt": "sp1", "items": [{"name": "加權上檔空間", "v": vv("up")}, {"name": "DCF 貢獻", "v": vv("a1")}, {"name": "Comparable 貢獻", "v": vv("a2")}]},
                {"name": "本益比（倍）", "fmt": "n1", "items": [{"name": "現價 ÷ 模型 FY2026 每股盈餘", "v": vv("pe0")}, {"name": "現價 ÷ 模型 FY2027 每股盈餘", "v": vv("pe1")},
                                                         {"name": "現價 ÷ 賣方 FY2027 每股盈餘預估", "v": vv("pec"), "ref": True}, {"name": "同業前瞻本益比中位數（對照）", "v": iv("pe_med"), "ref": True}]}],
     "caption": "左組：加權上檔空間與 DCF、Comparable 兩段貢獻（相對倍數未調整，貢獻為零；兩段合計等於上檔空間）。右組：現價對模型與賣方每股盈餘的倍數，灰色為賣方與同業（利害關係方資料）。"},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("px", "n0"), ("up", "sp1"), ("rt", ""), ("vg", "n0"), ("gj", ""), ("rec", ""), ("dist", "n1"))]},
    {"type": "note", "parts": ["@README!A9", "。同業只有三家，其中舜宇光學與 LG Innotek 是毛利率遠低於大立光的相機模組廠；相對倍數係數依本專案口徑不調整（缺同期歷史倍數）。"]},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "DCF 彙總（新台幣百萬元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n0"), ("pvtv", "n0"), ("ev", "n0"), ("tvsh", "p1"), ("ncs", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：折現率組成、淨現金與股數", "head": ["項目", "數值"],
     "rows": [[il(k), iv(k, f)] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("kd", "p1"), ("sh_v", "n2"), ("cash_base", "n0"), ("debt_base", "n0"), ("lti", "n0"), ("mi_bv", "n0"))]
             + [[f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n0"], [f"@DCF!A{DK['nc']}", f"@DCF!B{DK['nc']}|n0"], [f"@DCF!A{DBR['stub']}", f"@DCF!B{DBR['stub']}|n0"], [f"@DCF!A{DBR['lti']}", f"@DCF!B{DBR['lti']}|n0"]]},
    {"type": "table", "caption": "上檔歸因、倍數與子列比重", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("pd2", "n2"), ("pe0", "x1"), ("pe1", "x1"), ("pec", "x1"), ("pe2", "n2"), ("wk", ""),
                                                            ("pai", "p2"), ("paiv", "p2"), ("fau", "p1"), ("core", "p1"), ("tvs", "p1"), ("ncs", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：同業前瞻本益比與中位數", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!I3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"I{inr(k)}")] for k in ("ev_sunny", "ev_lgit", "ev_gseo", "ev_med", "pe_sunny", "pe_lgit", "pe_gseo", "pe_med", "pe_self")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與評等規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_dcf", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n2"), ("t_tgt", "n2"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使上檔空間為零（模型價值等於現價）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。光通訊新業務倍數的反解值，是現價要成立時，情境 B 該業務規模需要放大的倍數。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RV0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "opex", "opr", "op", "opm", "fin", "pbt", "tax", "nip", "mi", "ni", "nim", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opr", "opm", "nim", "nig"}
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（新台幣百萬元）× 情境 A／B／C 與毛利率（情境 B）：FY2024–FY2032", "x": f"@PL!D{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s, "D"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['gm']}", "（情境 B）"], "y": pl("gm", "B", "D"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 毛利率（右軸）。FY2024–FY2025 為實績，FY2026 為前三季實績加第四季模型（三情境相同），分化從 FY2027 開始；情境 A 的營收成長主要來自光通訊新業務。"},
    {"type": "note", "parts": ["會計口徑：IFRS（台灣上市公司申報口徑，即當地 GAAP）；公司沒有 Non-GAAP 指標，估值的每股盈餘與現金流都用同一口徑。業外以利息與投資收益為主，歷史年度含匯兌損益，預測期不預測匯兌。"]},
    {"type": "table", "caption": "標準損益表（IFRS；新台幣百萬元，EPS 為元）：FY2023–FY2025 實績、FY2026 前三季實績加第四季模型、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + ("p1" if k in PCT else "n2" if k in ("eps", "sh") else "n0") for c in STD] for k in STDROWS]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（新台幣百萬元）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（新台幣百萬元）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "毛利率", "fmt": "p1", "rows": {s: pl("gm", s, "F") for s in "ABC"}},
                 {"name": "每股盈餘（元）", "fmt": "n1", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣稅後業外與股利（新台幣百萬元；收支關卡用）", "fmt": "n0", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流（新台幣百萬元）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['fcfad']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n0"] * len(STD[3:])}}]}

def ptab(cap, keys):
    return {"type": "table", "caption": cap, "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]}

SCNF = [("core_fy27", "p0"), ("core_fy28", "p0"), ("core_mid", "p0"), ("core_lt", "p0"), ("fau_fy27", "n0"), ("fau_fy30", "n0"), ("fau_lt", "p0"), ("pshr", "p0"), ("gm_fy27", "p1"), ("gm_lt", "p1")]
drivers = {"id": "drivers", "title": "驅動因子：手機鏡頭、CPO 光纖陣列與機器人鏡頭 → 合併營收與利潤", "blocks": [
    {"type": "theme", "title": "CPO 光纖陣列營收（新台幣百萬元）× 情境 A／B／C 與手機鏡頭營收（情境 B）：FY2026–FY2032", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "n0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：", f"@PL!A{B['fau']}"], "y": pl("fau", s, "F"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['core']}", "（情境 B）"], "y": pl("core", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "長條＝三情境的光通訊新業務營收（情境 C 為零）；折線＝情境 B 手機與既有鏡頭營收（右軸）。兩者都是假設，光通訊的市場規模與份額未揭露。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"] for f, fm in SCNF]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "營收推導（情境 B；新台幣百萬元）：子列 → 光學產品分部 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['core']}-{B['gr']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n0"] * len(STD[3:]),
                "row_fmt": {str(B["gr"]): {c: "p1" for c in STD[3:]}, str(B["cam"]): {c: "n2" for c in STD[3:]}}}},
    {"type": "table", "caption": "實體 AI 子列推導（情境 B）：共用零組件線的相機模組市場 × 鏡頭占模組價值 × 份額 × 匯率", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[4:]],
     "rows": [[f"@PL!A{B['camm']}"] + [f"@PL!{c}{B['camm']}|n1" for c in STD[4:]], [f"@PL!A{B['cam']}"] + [f"@PL!{c}{B['cam']}|n2" for c in STD[4:]],
              [f"@PL!A{B['pai']}"] + [f"@PL!{c}{B['pai']}|p2" for c in STD[4:]]]},
    {"type": "table", "collapse": True, "summary": "展開：共用零組件線的相機模組市場情境（高／基準／低，對應情境 A／B／C；百萬美元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f'cam_fy{y}_scn')}", f"@In!D{inr(f'cam_fy{y}_scn')}|n1", f"@In!E{inr(f'cam_fy{y}_scn')}|n1", f"@In!F{inr(f'cam_fy{y}_scn')}|n1"] for y in range(27, 33)]},
    {"type": "h3", "text": "一、手機與既有光學鏡頭與當年度錨點"},
    ptab("有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）",
         (("dec_adj", "p0"), ("gm_q4", "p1"), ("opx_q4", "p1"), ("nonop_q4", "n0"), ("core_adj", "p0"), ("cust_loss", "p0"), ("core_fy27_B", "p0"), ("core_fy28_B", "p0"), ("core_mid_B", "p0"), ("core_lt_B", "p0"),
          ("gm_fy27_B", "p1"), ("gm_lt_B", "p1"), ("gm_adj", "p1"))),
    {"type": "h3", "text": "二、CPO 光纖陣列（光通訊）與機器人、自駕相機鏡頭（實體 AI）"},
    ptab("有敏感度區間的參數", (("fau_fy27_B", "n0"), ("fau_fy30_B", "n0"), ("fau_lt_B", "p0"), ("fau_k", "n2"), ("fau_gm", "p1"), ("lens_k", "p0"), ("pshr_B", "p0"), ("fx", "n2"))),
    {"type": "h3", "text": "三、利潤結構與全公司（現金流、資產負債、折現）"},
    ptab("有敏感度區間的參數", (("opx_r", "p1"), ("nonop_x", "n0"), ("tax_w", "p1"), ("mi_r", "p1"), ("da_est", "n0"), ("cx_est", "n0"), ("fc_da", "p1"), ("fc_cx", "p1"),
                             ("fc_cx_lt", "p1"), ("fc_wc", "p0"), ("lti_k", "n2"), ("beta", "n3"), ("erp", "p1"), ("kd", "p1"),
                             ("g_adj", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("w_dcf", "p0"), ("ev_med", "n2"))),
    {"type": "table", "collapse": True, "summary": "展開：固定輸入（實績、資產負債與股數）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag"] for k in ["oct_rev", "div_26", "cash_base", "debt_base", "lti", "mi_bv", "sh_old", "sh_base", "sh_v", "payout"]]}]}

RE = wb["對帳"]
RC_END = find(RC, "機器人與 Robotaxi 相機鏡頭營收 FY2030", exact=False)
recon = {"id": "recon", "title": "對帳：賣方預估、公司說法與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{RC_END}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1", ""],
                "row_fmt": {str(find(RC, "FY2026 第 4 季隱含毛利率", exact=False)): {c: "p1" for c in "BCD"}, str(find(RC, "FY2026 營收", exact=False)): {c: "n0" for c in "BCD"},
                            str(find(RC, "FY2027 CPO", exact=False)): {c: "p1" for c in "BCD"}, str(RC_END): {c: "n2" for c in "BCD"}}}},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（共用零組件、人形）與實體 AI 比重", "head": [f"@對帳!{c}2" for c in "ABCGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE.max_row}", "cols": ["A", "B", "C", "G", "I"], "fmts": ["", "", "", "tag", ""]}}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價、利率與倍數的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n0"), ("fx", "n3"), ("rf", "p2"), ("pe_self", "n2"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未取得」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：標為「未取得」的項目", "sheets": {"Hist": ["A", "E"], "對帳": ["A", "C"]}, "empty": "沒有標為未取得的項目。"}]}

cfg = {"company": "大立光 Largan Precision", "ticker": "3008.TW", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "手機鏡頭毛利率能否從低點回升、光通訊新業務能否放量，足以支持現價；機器人與自駕相機鏡頭（實體 AI）對結論有多重要",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：手機鏡頭毛利率回升、光通訊新業務大幅放量）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（保守：手機鏡頭衰退、光通訊新業務未量產）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}

# ---- 不得引用目標價儲存格（台股） ----
FORBID = set()
for k in ("dcfr", "cu", "ca", "tps"): FORBID |= {f"Val!{c}{VR[k]}" for c in "BCDE"}
for k in ("tp", "dcf", "cmp", "bnd", "pe"): FORBID.add(f"Val!B{VR[k]}")
for k in ("eq", "psv", "d12", "alt"):
    t = D.cell(DBR[k], 1).value
    FORBID |= {f"DCF!B{find(D, t, s0)}" for s0 in (DA, DB, DC)}
FORBID |= {f"Sens!{c}{r}" for c in "DF" for r in range(SH, SE.max_row + 1)} | {"Sens!B2", "Sens!D2"}
FORBID |= {f"README!A{r}" for r in range(1, RD.max_row + 1) if re.search(r"目標價 [\d,]+ 元|DCF [\d,]+、|升一級／降一級）", str(RD.cell(r, 1).value))}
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
