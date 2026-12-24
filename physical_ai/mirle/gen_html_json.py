# 產生 physical_ai/mirle/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 台股模型對外不公開目標價：本頁不引用任何目標價儲存格（Val 的 DCF／Comparable／情境／加權目標價、翻轉價、隱含本益比、賣方目標價，
# DCF 頁股權價值與每股價值，Sens 的目標價欄與快照基準值，Recon 目標價列，In 頁賣方目標價，README 含目標價的列）；結尾以 FORBID 檢查。
# 用法：python3 physical_ai/mirle/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/mirle/html.json
# 版面寫法沿用 physical_ai/bizlink/gen_html_json.py（台股、已核對）。
import glob, json, os, re, sys
import openpyxl
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl

HERE = os.path.dirname(os.path.abspath(__file__))
X = sys.argv[1] if len(sys.argv) > 1 else sorted(glob.glob(os.path.join(HERE, "dist", "*.xlsx")))[0]
wb = openpyxl.load_workbook(X, data_only=True)
P, V, I, D, SE, RC, Q, RD, RE, RK = (wb[n] for n in ("PL", "Val", "In", "DCF", "Sens", "Recon", "Q", "README", "對帳", "Risk"))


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


LABS = {"semi": "營收：半導體設備系統", "log": "營收：智慧自動化系統（智慧物流；線 3）", "panel": "營收：光電面板自動化系統", "oth": "營收：其他自動化產品", "dig": "營收：數位科技",
        "mkt": "參考：AS/RS 市場（十億美元，線 3）", "rev": "營收（合併）", "chk1": "檢查：產品別合計 − 營收（應為 0）", "gr": "營收年增率", "cogs": "營業成本", "gp": "毛利",
        "gm": "毛利率", "opex": "營業費用", "op": "營業利益", "opm": "營業利益率", "fin": "業外淨額（稅前淨利 − 營業利益）", "pbt": "稅前淨利", "tax": "所得稅",
        "cont": "稅後淨利（含非控制權益）", "nci": "非控制權益損益", "ni": "稅後淨利（歸屬母公司）", "nim": "淨利率", "sh": "加權平均股數（百萬股）", "eps": "EPS（基本，元）",
        "nig": "淨利年增率", "da": "折舊攤銷", "cx": "資本支出", "dwc": "營運資金增加", "fcff": "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "div": "現金股利",
        "fcfad": "自由現金流扣股利（收支關卡用）", "pai": "實體 AI 分部（智慧物流）占營收"}
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = dict(hdr=h + 1, **{k: find(P, t, h) for k, t in LABS.items()})
B = PR["B"]
YC = "CDEFGHIJKL"   # PL：C＝FY2023 … L＝FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VR = {k: find(V, t) for k, t in dict(tp="加權目標價（元）", dcf="DCF 目標價（情境加權）", cmp="Comparable 目標價（情境加權，進加權）", px="現價（In 頁 px）", up="上檔空間",
                                       rt="估值評等（只看上檔空間）", vg="入不敷出判定用：情境 B 合計", gj="入不敷出判定", rec="投資建議", dist="距最近級距邊界（百分點）",
                                       bnd="翻轉目標價：升一級／降一級", a1="上檔三段歸因：DCF 貢獻", a2="上檔三段歸因：未調整 Comparable 貢獻", a3="上檔三段歸因：相對倍數調整貢獻",
                                       pd2="期間：持有（股價日 → 目標價時點，年）", wk="WACC／ke／g／RONIC", pe="隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS",
                                       pe1="現價 ÷ 情境 B FY2027 EPS", pe2="現價 ÷ 情境 B FY2027 EPS，相對同業中位數的倍數", pea="現價 ÷ 情境 A FY2027 EPS",
                                       core="FY2026 EPS 扣除第 3 季一次性業外利益後（情境 B；粗估，未調稅）", pai="實體 AI 分部（智慧物流）占 FY2026 合併營收（情境 B）",
                                       pai30="實體 AI 分部（智慧物流）占 FY2030 合併營收（情境 B）", semi="半導體設備系統占 FY2027 合併營收（情境 B）").items()}
for k, t in dict(dcfr="DCF 情境價值推到 12 個月後", cu="Comparable（未調整）", ca="Comparable（相對倍數調整後", tps="各情境目標價", gate="收支關卡：", cons="市場共識目標價",
                 paiv="實體 AI 分部占加權目標價").items():
    VR[k] = find(V, t, exact=False)
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")

DK = {k: find(D, t) for k, t in dict(ke="ke（股權成本）", e="股權市值 E（百萬元）", dd="負債 D（借款與公司債＋租賃）", kd="稅後 kd", wacc="WACC", g="永續成長率 g＝MIN(上限, 無風險利率)", ronic="RONIC").items()}
DK["nc"] = find(D, "淨現金與非營業資產", exact=False)
DB = find(D, "情境 B（基準）")
DT = dict(pvx="明確期現值合計", tv="終值（FY2032 年底）", pvtv="終值現值", ev="企業價值 EV", eq="股權價值", psv="每股價值（評價日）",
          d12="DCF 情境價值推到 12 個月後（×(1＋ke)^t − 期間股利）", tvsh="終值占 EV", alt="終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到 12 個月後）",
          stub="＋Stub 期 FCFF（FY2026 FCFF × Stub 比例）", nc2="＋淨現金與非營業資產（2026-06-30 加期後籌資事件）")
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
                    "head": [f"@Sens!{c}{SH}" for c in "AEGH"],
                    "rowgen": {"sheet": "Sens", "rows": f"{SH + 1}-{s_end}", "cols": ["A", "E", "G", "H"], "fmts": ["", "sp1", "sp1", ""]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['up']}", vv("up", "B", "sp1"), ["估值評等 ", vv("rt")]],
                  [il("px"), iv("px", "n1"), ["股價基準日 ", iv("px_date")]],
                  [f"@Val!A{VR['vg']}", vv("vg", "B", "n0"), ["百萬元，收支關卡", vv("gj")]]],
        "note": ["上檔空間 ", vv("up", "B", "sp1"), "，距評等邊界 ", vv("dist", "B", "n1"), " 個百分點；只看樂觀情境時估值評等為", f"@Sens!H{find(SE, '只看情境 A')}",
                 "。評等由半導體廠搬運設備決定，實體 AI 分部（智慧物流）只占營收 ", vv("pai", "B", "p1"), "。現價是模型下一年度每股盈餘的 ", vv("pe1", "B", "x1"), " 倍。台股模型不公開目標價。"]}

QR = {k: find(Q, t) for k, t in dict(rev="營收", gm="毛利率", op="營業利益", opm="營業利益率", ni="歸屬母公司淨利", eps="基本 EPS（元）", fin="業外淨額（稅前淨利 − 營業利益）").items()}
QC = "H"   # 3Q26
thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "合併營收依產品別堆疊（新台幣百萬元）與實體 AI 分部占營收：FY2026–FY2032（情境 B）", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("semi", "#0b7a80"), ("log", "#b4472f"), ("panel", "#6fa8dc"), ("oth", "#c29a2b"), ("dig", "#9e9e9e"))],
     "lines": [{"name": [f"@PL!A{B['pai']}"], "y": pl("pai", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝公司法說會固定揭露的五個產品別（合計等於合併營收）；紅色＝智慧自動化系統（智慧物流與自動倉儲，實體 AI 線三）；折線＝智慧物流占合併營收（右軸）。這是模型輸出，非獨立證據。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：半導體設備系統 FY2027 營收年增（情境 B ", iv("gsemi_fy27_B", "p0"), "）與 FY2028 年增（", iv("gsemi_fy28_B", "p0"), "）、FY2027 起毛利率（", iv("gm_B", "p1"),
         "）、營業費用彈性（", iv("opex_el", "n2"), "）、同業前瞻本益比中位數（", iv("pe_med", "n1"), " 倍）。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：上檔空間 ", vv("up", "B", "sp1"), "（DCF 貢獻 ", vv("a1", "B", "sp1"), "、Comparable 貢獻 ", vv("a2", "B", "sp1"), "），投資建議", vv("rec"), "；距評等邊界 ", vv("dist", "B", "n1"), " 個百分點。"],
        ["本益比：現價是模型情境 B 的 FY2027 每股盈餘的 ", vv("pe1", "B", "x1"), " 倍、情境 A 的 ", vv("pea", "B", "x1"), " 倍；同業前瞻本益比中位數 ", iv("pe_med", "n1"), " 倍。"],
        ["財報：最近一季營收 ", f"@Q!{QC}{QR['rev']}|n0", " 百萬元、毛利率 ", f"@Q!{QC}{QR['gm']}|p1", "、營業利益率 ", f"@Q!{QC}{QR['opm']}|p1", "；業外淨額 ", f"@Q!{QC}{QR['fin']}|n0",
         " 百萬元（來源未找到，模型視為一次性），扣除後 FY2026 每股盈餘約 ", vv("core", "B", "n2"), " 元。"],
        ["實體 AI：智慧物流占 FY2026 營收 ", vv("pai", "B", "p1"), "、FY2030 ", vv("pai30", "B", "p1"), "；把它歸零時加權價值降 ", vv("paiv", "B", "p1"), "（費用不隨之調整，為上界）。評等由半導體設備系統決定（占 FY2027 營收 ",
         vv("semi", "B", "p1"), "）。"]]},
    {"type": "note", "parts": ["@README!A10"]},
    {"type": "h3", "text": "失效條件與範圍"},
    {"type": "note", "parts": ["@README!A6"]},
    {"type": "note", "parts": ["@README!A7"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "compare", "title": "上檔空間與歸因，以及現價對每股盈餘的倍數（本模型目標價依台股規則不公開；現價見頁首）",
     "groups": [{"name": "上檔空間與歸因", "fmt": "sp1", "items": [{"name": "加權上檔空間", "v": vv("up")}, {"name": "DCF 貢獻", "v": vv("a1")}, {"name": "Comparable 貢獻", "v": vv("a2")}]},
                {"name": "本益比（倍）", "fmt": "n1", "items": [{"name": "現價 ÷ 模型情境 B FY2027 每股盈餘", "v": vv("pe1")}, {"name": "現價 ÷ 模型情境 A FY2027 每股盈餘", "v": vv("pea")},
                                                         {"name": "同業前瞻本益比中位數", "v": iv("pe_med"), "ref": True}]}],
     "caption": "左組：加權上檔空間與 DCF、Comparable 兩段貢獻（相對倍數未調整，貢獻為零；兩段合計等於上檔空間）。右組：現價對模型每股盈餘的倍數，灰色為同業（本專案各同業模型的 FY2027 每股盈餘）。"},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("px", "n1"), ("up", "sp1"), ("rt", ""), ("vg", "n0"), ("gj", ""), ("rec", ""), ("dist", "n1"))]},
    {"type": "note", "parts": ["@README!A9"]},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "DCF 彙總（新台幣百萬元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n0"), ("pvtv", "n0"), ("ev", "n0"), ("nc2", "n0"), ("tvsh", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：折現率組成、淨現金與股數（淨現金以最近一期半年報明細加期後籌資事件推算）", "head": ["項目", "數值"],
     "rows": [[il(k), iv(k, f)] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("kd", "p2"), ("sh_v", "n1"), ("cash_v", "n0"), ("debt_v", "n0"), ("lease_v", "n0"),
                                            ("inv_v", "n0"), ("mi_v", "n0"), ("spo_px", "n0"))]
             + [[f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n0"], [f"@DCF!A{DK['dd']}", f"@DCF!B{DK['dd']}|n0"], [f"@DCF!A{DBR['stub']}", f"@DCF!B{DBR['stub']}|n0"]]},
    {"type": "table", "caption": "上檔歸因、倍數與實體 AI 比重", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("pd2", "n2"), ("pe1", "x1"), ("pea", "x1"), ("pe2", "n2"), ("wk", ""),
                                                            ("core", "n2"), ("pai", "p1"), ("pai30", "p1"), ("paiv", "p1"), ("semi", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：同業前瞻本益比與中位數（報價日皆為股價基準日；分母為本專案各模型情境 B 的 FY2027 每股盈餘）", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}")] for k in ("pe_daifuku", "pe_kion", "pe_autostore", "pe_fanuc", "pe_yask", "pe_hiwin", "pe_med")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與評等規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_dcf", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n2"), ("t_tgt", "n2"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使上檔空間為零（模型價值等於現價）及落在評等邊界所需的值，其他輸入不變。只動情境 B 的單一驅動時，樂觀與保守情境不動。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RV0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opm", "nim", "nig"}
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（新台幣百萬元）× 情境 A／B／C 與營業利益率（情境 B）：FY2024–FY2032", "x": f"@PL!D{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s, "D"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B", "D"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 營業利益率（右軸）。FY2024–FY2025 為實績，FY2026 為前三季實績加第四季推算（三情境相同），分化從 FY2027 開始。"},
    {"type": "note", "parts": ["會計口徑：IFRS（台灣上市公司申報口徑，即當地 GAAP）；本模型沒有 Non-GAAP 調整指標，估值的每股盈餘與現金流都用同一口徑。FY2026 淨利含第三季業外利益（來源未找到，視為一次性），FY2027 起業外假設為零。"]},
    {"type": "table", "caption": "標準損益表（IFRS；新台幣百萬元，EPS 為元）：FY2023–FY2025 實績、FY2026 前三季實績加第四季推算、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + ("p1" if k in PCT else "n2" if k in ("eps", "sh") else "n0") for c in STD] for k in STDROWS]},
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

SCNF = [("gsemi_fy27", "p0"), ("gsemi_fy28", "p0"), ("gsemi_mid", "p0"), ("gsemi_lt", "p0"), ("glog_x27", "p0"), ("gm", "p1"),
        ("mkt_fy26", "n2"), ("mkt_fy28", "n2"), ("mkt_fy30", "n2"), ("mkt_fy32", "n2")]
drivers = {"id": "drivers", "title": "驅動因子：半導體接單、智慧物流（線三）與其他產品 → 合併營收與利潤", "blocks": [
    {"type": "theme", "title": "半導體設備系統營收（新台幣百萬元）× 情境 A／B／C 與毛利率（情境 B）：FY2026–FY2032", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：", f"@PL!A{B['semi']}"], "y": pl("semi", s, "F"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['gm']}", "（情境 B）"], "y": pl("gm", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "長條＝三情境的半導體設備系統營收（晶圓廠、先進封裝與載板廠的廠內搬運），是評等的主要驅動；折線＝情境 B 毛利率（右軸）。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"] for f, fm in SCNF]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "營收推導（情境 B；新台幣百萬元）：產品別 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[2:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['semi']}-{B['gr']}", "cols": ["A"] + STD[2:], "fmts": [""] + ["n0"] * len(STD[2:]),
                "row_fmt": {str(B["gr"]): {c: "p1" for c in STD[2:]}, str(B["mkt"]): {c: "n2" for c in STD[2:]}}}},
    {"type": "table", "caption": "實體 AI 分部（智慧物流）占營收（情境 A／B／C）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[2:]],
     "rows": [[["情境 ", s]] + [f"@PL!{c}{PR[s]['pai']}|p1" for c in STD[2:]] for s in "ABC"]},
    {"type": "h3", "text": "一、半導體設備系統與 FY2026 錨點（前三季實績加第四季推算）"},
    ptab("有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）",
         (("qtr4_k", "n2"), ("qtr4_gm", "p1"), ("qtr4_opex", "p1"), ("qtr4_nonop", "n0"), ("mix26_semi", "p0"), ("gsemi_fy27_B", "p0"), ("gsemi_fy28_B", "p0"), ("gsemi_mid_B", "p0"), ("gsemi_lt_B", "p0"))),
    {"type": "h3", "text": "二、智慧物流（實體 AI 線三）、面板與其他產品"},
    ptab("有敏感度區間的參數", (("mix26_log", "p0"), ("part_log", "n2"), ("glog_x27_B", "p0"), ("gpanel", "p0"), ("goth", "p0"), ("log_k", "n2"))),
    {"type": "h3", "text": "三、利潤結構與全公司（現金流、資產負債、折現）"},
    ptab("有敏感度區間的參數", (("gm_B", "p1"), ("opex_el", "n2"), ("nonop", "n0"), ("tax_w", "p1"), ("capex_fy26", "n0"), ("fc_da", "p1"), ("fc_cx", "p1"), ("fc_wc", "p0"), ("pay", "p0"),
                             ("sh_out", "n1"), ("spo_px", "n0"), ("inv_k", "n2"), ("gain_k", "n2"), ("beta", "n3"), ("erp", "p1"), ("g_cap", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("w_dcf", "p0"), ("pe_med", "n2"))),
    {"type": "table", "collapse": True, "summary": "展開：固定輸入（前三季實績、十月營收、推算的淨現金與股數）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag"] for k in ["ytd_rev", "ytd_gp", "ytd_op", "ytd_pbt", "ytd_ni", "ytd_eps", "oct_rev", "nov_rev", "bklg_nov", "q3_gain", "qtr4_rev", "rev_fy26", "gm_fy26",
                                                                  "mix25_semi", "mix25_log", "mix25_panel", "mix25_oth", "mix25_dig", "cash_v", "debt_v", "sh_v", "kd"]]}]}

RC_TP = find(RC, "加權目標價 vs", exact=False)
RC_ROWS = [r for r in range(3, RV0) if isinstance(RC.cell(r, 1).value, str) and r != RC_TP and not RC.cell(r, 1).value.startswith("反解")]
def rcfmt(r):
    lab = RC.cell(r, 1).value
    return "p1" if ("占營收" in lab or "利益率" in lab) else "n2" if ("EPS" in lab or "÷" in lab) else "n0"
recon = {"id": "recon", "title": "對帳：公司說法、資料商與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rows": [[f"@Recon!A{r}"] + [f"@Recon!{c}{r}|{rcfmt(r)}" for c in "BCD"] + [f"@Recon!E{r}"] for r in RC_ROWS]},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（線三倉儲物流自動化）與多角化揭露", "head": [f"@對帳!{c}2" for c in "ABCGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE.max_row}", "cols": ["A", "B", "C", "G", "I"], "fmts": ["", "", "", "tag", ""]}}]}

status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價、利率與倍數的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n1"), ("rf", "p2"), ("crp", "p2"), ("beta", "n3"), ("pe_med", "n2"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未取得」與「未找到」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：季度與產品別資料中標為「未取得」的項目", "sheets": {"Q": ["A"]}, "empty": "沒有標為未取得的項目。"},
    {"type": "scan", "needle": "未找到", "collapse": True, "summary": "展開：風險登錄中標為「未找到」的項目", "sheets": {"Risk": ["A"]}, "empty": "沒有標為未找到的項目。"}]}

cfg = {"company": "盟立自動化 Mirle", "ticker": "2464.TW", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "先進封裝與載板擴產帶來的接單能多快轉成營收、營業利益率能拉到多高，能否支持現價；倉儲物流自動化（實體 AI 線三）對結論有多重要",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：接單快速轉營收、毛利率提高）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（保守：專案遞延、半導體資本支出循環下行）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}

# ---- 不得引用目標價儲存格（台股） ----
FORBID = set()
for k in ("dcfr", "cu", "ca", "tps"): FORBID |= {f"Val!{c}{VR[k]}" for c in "BCDE"}
for k in ("tp", "dcf", "cmp", "bnd", "pe", "cons"): FORBID.add(f"Val!B{VR[k]}")
for k in ("eq", "psv", "d12", "alt"):
    t = D.cell(DBR[k], 1).value
    FORBID |= {f"DCF!B{find(D, t, s0)}" for s0 in (DA, DB, DC)}
FORBID |= {f"Sens!{c}{r}" for c in "DF" for r in range(SH, SE.max_row + 1)} | {"Sens!B2", "Sens!D2"}
FORBID |= {f"Recon!{c}{RC_TP}" for c in "BCD"} | {f"In!{c}{inr('cons_tp')}" for c in "DEF"}
FORBID |= {f"README!A{r}" for r in range(1, RD.max_row + 1) if re.search(r"目標價 [\d,.]+ 元|DCF [\d,.]+、|翻轉目標價", str(RD.cell(r, 1).value))}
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
# 文字掃描：引用到的文字儲存格不得含目標價字樣與數字（例如 README、Recon 說明欄）
for ref in sorted(refs):
    sh, co = ref.split("!")
    v = wb[sh][co].value
    if isinstance(v, str) and any(m.group(1) == "" for m in re.finditer(r"(?:目標價(?!時點)|賣方平均)[^0-9]{0,12}[\d,.]+(%?)", v)):   # 百分比（占比、上檔）不算目標價
        raise AssertionError(f"html.json 引用的文字含目標價數字：{ref}：{v[:80]}")
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X, f"引用 {len(refs)} 格；目標價儲存格 0 格")
