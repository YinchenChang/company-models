# 產生 physical_ai/catl/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/catl/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/catl/html.json
# 以 physical_ai/samsung_sdi/gen_html_json.py 為範本改寫（五個官方分部、兩條實體 AI 命題子列、淨現金與長期投資）。
import glob, json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_catl as M

X = sys.argv[1] if len(sys.argv) > 1 else sorted(glob.glob(os.path.join(HERE, "dist", "*.xlsx")))[0]
wb = openpyxl.load_workbook(X, data_only=True)
P, V, I, D, SE, RC, Q = wb["PL"], wb["Val"], wb["In"], wb["DCF"], wb["Sens"], wb["Recon"], wb["Q"]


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

SEGS = M.SEGS
LABS = dict(zip(M.KEYS, M.LAB))
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = dict(hdr=h + 1, **{k: find(P, t, h) for k, t in LABS.items()})
B = PR["B"]
YC = "CDEFGHIJKL"
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VT = dict(dcfr="DCF 情境價值推到", cu="Comparable（未調整）", ca="Comparable（相對倍數調整後", cl="Comparable（對照：改用 LG Energy Solution", tps="各情境目標價",
          tp="加權目標價（人民幣）", dcf="DCF 目標價（情境加權）",
          cmp="Comparable 目標價（情境加權；相對倍數調整後", cmpu="Comparable 目標價（情境加權；未調整", px="現價（In 頁 px）", up="上檔空間", rt="估值評等（只看上檔空間）",
          gate="收支關卡：", rec="投資建議", dist="距最近級距邊界", bnd="翻轉目標價", a1="上檔三段歸因：DCF 貢獻", a2="上檔三段歸因：未調整 Comparable 貢獻",
          a3="上檔三段歸因：相對倍數調整貢獻", na="改用 LG Energy Solution 倍數時的加權目標價", nau="改用 LG Energy Solution 倍數時的上檔空間", nar="改用 LG Energy Solution 倍數時的估值評等",
          flip="改用 LG Energy Solution 倍數是否翻轉評等", pd2="期間：持有", wk="WACC／ke／g／RONIC", pe="隱含前瞻 P/E", pe1="現價 ÷ 情境 B FY2027 EPS", pe0="現價 ÷ 情境 B FY2026 EPS",
          pec="現價隱含企業價值（市值", pe2="加權目標價隱含企業價值", eb="情境 B FY2027 EBITDA", mul="進加權的 Comparable 倍數", nc="淨現金＋長期投資", ncs="上列占現價比重",
          hum="實體 AI：人形機器人電池子列占 FY2030", rtx="實體 AI：Robotaxi 電池子列", pai="實體 AI：兩條子列合計", paiop="實體 AI：兩條子列占 FY2030 營業利益",
          pws="動力電池系統占 FY2026", ess="儲能電池系統占 FY2026", ban="橫幅：評等邊界與倍數說明")
VR = {k: find(V, t, exact=False) for k, t in VT.items()}
VR["gj"] = find(V, "入不敷出判定")
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")
def va(k): return f"@Val!A{VR[k]}"

DB = find(D, "情境 B（基準）")
DK = {k: find(D, t, exact=False) for k, t in dict(ke="ke（股權成本）", e="股權市值 E", dd="負債 D", kd="稅後 kd", wacc="WACC", g="永續成長率 g", ronic="RONIC", nc="淨現金（",
                                                   bx="非營業資產與類債淨額").items()}
DT = dict(pvx="明確期現值合計", tv="終值（FY2032 年底）", pvtv="終值現值", ev="企業價值 EV", eq="股權價值", psv="每股價值（評價日", d12="DCF 情境價值推到", tvsh="終值占 EV", alt="終值替代法", selfc="終值假設是否自洽")
DBR = {k: find(D, t, DB, exact=False) for k, t in DT.items()}
DA, DC = find(D, "情境 A（樂觀）"), find(D, "情境 C（保守）")
def dsc(k):
    return [f"@DCF!B{find(D, DT[k], DA, exact=False)}", f"@DCF!B{DBR[k]}", f"@DCF!B{find(D, DT[k], DC, exact=False)}"]

# ---------------- 敏感度 ----------------
SH = find(SE, "驅動")
s_rows = [r for r in range(SH + 1, SE.max_row + 1) if isinstance(SE.cell(r, 5).value, (int, float))]
lo = [r for r in s_rows if str(SE.cell(r, 1).value).endswith("（低）")]
hi = [r for r in s_rows if str(SE.cell(r, 1).value).endswith("（高）")]
oth = [r for r in s_rows if r not in lo and r not in hi]
s_end = max(s_rows)
TOR = {"type": "tornado", "sheet": "Sens", "label_col": "A", "value_col": "E", "fmt": "sp1"}
def big(rs): return [r for r in rs if abs(SE.cell(r, 5).value) >= 0.1]
def small(rs): return [r for r in rs if 1e-4 < abs(SE.cell(r, 5).value) < 0.1]   # 變動近零（未達 0.01%）的案例只列在全部案例表（龍捲風長條寬度不得為零）
def main_tor(side, rs):
    if big(rs):
        return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（變動達兩位數百分比的案例）", rows=",".join(map(str, big(rs))))
    return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（沒有變動達兩位數百分比的案例；列出影響最大者）", rows=",".join(map(str, sorted(rs, key=lambda r: -abs(SE.cell(r, 5).value))[:1])))
sens_blocks = [main_tor("低", lo), main_tor("高", hi),
               {"type": "note", "parts": ["@Sens!A1"]},
               {"type": "kv", "items": [["@Sens!A2", "@Sens!B2|n2"], ["@Sens!C2", "@Sens!D2|n2"], ["@Sens!A4", "@Sens!D4"], ["@Sens!A3", "@Sens!D3"]]}]
if oth:
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、終值替代法、折現率改為固定值", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in small(rs) if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True,
                                summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（加權目標價、DCF 目標價與估值評等）",
                    "head": [f"@Sens!{c}{SH}" for c in "ABDEFGH"],
                    "rowgen": {"sheet": "Sens", "rows": f"{SH + 1}-{s_end}", "cols": ["A", "B", "D", "E", "F", "G", "H"], "fmts": ["", "", "n2", "sp1", "n2", "sp1", ""]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

SW9 = find(SE, "WACC 改為 9%")
hero = {"rec": vv("rec"),
        "tiles": [[va("tp"), vv("tp", "B", "n2"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [va("dcf"), vv("dcf", "B", "n2"), ""],
                  [va("cmp"), vv("cmp", "B", "n2"), ""],
                  [il("px"), iv("px", "n2"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等 ", vv("rt"), "；收支關卡", vv("gj"), "。", vv("ban"),
                 f"@Sens!A{SW9}", " 時加權目標價 ", f"@Sens!D{SW9}|n2", " 元（", f"@Sens!H{SW9}", "）。",
                 "評等取決於動力電池與儲能的毛利率、人民幣低利率下的折現率，以及企業價值倍數法採用哪一家同業；實體 AI 電池占比極低，不是承重項。"]}

QH = 2
QP = find(Q, "動力電池系統營收"); QM = find(Q, "合併營收"); QG = find(Q, "毛利率：動力電池系統"); QGE = find(Q, "毛利率：電池礦產資源與其他業務合計", exact=False)
thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "分部營收（十億人民幣）與合併毛利率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "C"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "C"), "color": c} for k, c in (("c_pw", "#0b7a80"), ("c_es", "#7fb8bb"), ("c_mt", "#c9b98f"), ("c_mn", "#d9a08f"), ("c_ot", "#a5a5a5"))],
     "lines": [{"name": [f"@PL!A{B['gm']}"], "y": pl("gm", "B", "C"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝五個官方分部營收，折線＝合併毛利率（右軸）。FY2023–FY2025 為實績，FY2026 為上半年分部實績加下半年假設，之後為情境 B。動力電池占營收七成，儲能成長最快。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：動力電池長期毛利率（情境 B ", iv("gml_pw_B", "p1"), "）、儲能長期毛利率（", iv("gml_es_B", "p1"), "）、企業價值倍數法採用的倍數（",
         vv("mul", "B", "n1"), " 倍；同業三家 EV/EBITDA 中位數）與折現率（", vv("wk"), "）。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8", " ", "@README!A4"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n2"), " 元（DCF ", vv("dcf", "B", "n2"), "、Comparable ", vv("cmp", "B", "n2"), "），對現價 ", iv("px", "n2"), " 元上檔 ", vv("up", "B", "sp1"),
         "，投資建議", vv("rec"), "。DCF 單法遠高於倍數法，主因是人民幣無風險利率低（", iv("rf", "p2"), "）使折現率低。"],
        ["倍數：扣除淨現金與長期投資後，現價隱含企業價值為情境 B 下一年度 EBITDA 的 ", vv("pec", "B", "x1"), "，同業中位數為 ", iv("ev_med", "x1"),
         "；淨現金與投資（扣非控制權益）每股 ", vv("nc", "B", "n2"), " 元，占現價 ", vv("ncs", "B", "p0"), "。", f"@Sens!A{SW9}", " 時加權目標價 ", f"@Sens!D{SW9}|n2", " 元（", f"@Sens!H{SW9}", "）。"],
        ["毛利率：動力電池毛利率由 FY2025 ", f"@Q!C{QG}|p1", " 降到 2026 上半年 ", f"@Q!E{QG}|p1", "；情境 B FY2027 起合併毛利率 ", f"@PL!G{B['gm']}|p1", "。"],
        ["實體 AI：情境 B FY2030 人形機器人與 Robotaxi 電池子列合計只占合併營收 ", vv("pai", "B", "p2"), "；公司未揭露任何實體 AI 電池營收。結論不靠實體 AI。"],
        "@README!A6"]},
    {"type": "h3", "text": "範圍與實體 AI 比重"},
    {"type": "note", "parts": ["@README!A7", " ", "@README!A9"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "目標價與現價（人民幣；豎線＝現價）", "fmt": "n2",
     "items": [{"label": va("dcf"), "value": vv("dcf"), "series": 1}, {"label": va("cmp"), "value": vv("cmp"), "series": 2},
               {"label": va("tp"), "value": vv("tp"), "series": 0}, {"label": va("na"), "value": vv("na"), "series": 2}],
     "ref": {"label": il("px"), "value": iv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[va(k), vv(k, "B", f)] for k, f in (("dcf", "n2"), ("cmp", "n2"), ("cmpu", "n2"), ("tp", "n2"), ("px", "n2"), ("up", "sp1"), ("rt", ""), ("gj", ""), ("rec", ""), ("dist", "n1"), ("bnd", ""),
                                                  ("na", "n2"), ("nau", "sp1"), ("nar", ""), ("flip", ""))]},
    {"type": "table", "caption": "WACC 敏感度案例：目標價與評等（整本重算）", "head": [f"@Sens!{c}6" for c in "ADEH"],
     "rows": [[f"@Sens!A{SW9}", f"@Sens!D{SW9}|n2", f"@Sens!E{SW9}|sp1", f"@Sens!H{SW9}"]]},
    {"type": "note", "parts": ["同業口徑：同業為 LG Energy Solution、Samsung SDI（兩者讀本專案個股模型的情境 B 預估）與 Panasonic（整家公司口徑），倍數一律為股價基準日收盤企業價值 ÷ FY2027 前瞻 EBITDA；中國電池同業報價不在收盤檔，未納入。", "@In!H" + str(inr("ev_med"))]},
    {"type": "note", "parts": ["估值邊界：", "@README!A5", "。只看保守情境時情境目標價為 ", vv("tps", "D", "n2"), " 元、只看樂觀情境為 ", vv("tps", "B", "n2"), " 元。"]},
    {"type": "table", "caption": "情境目標價（人民幣）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3", "@Val!E3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['dcfr']}-{VR['tps']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "n2", "n2", "n2"]}},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "DCF 彙總（十億人民幣；每股為人民幣）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("ev", "n1"), ("eq", "n1"), ("psv", "n2"), ("d12", "n2"), ("tvsh", "p1"), ("selfc", ""))]},
    {"type": "table", "collapse": True, "summary": "展開：DCF 其他項目、淨現金橋與折現率組成", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n1"), ("tv", "n1"), ("pvtv", "n1"), ("alt", "n2"))]
             + [[il(k), iv(k, f), "", ""] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("kd", "p2"), ("sh_v", "n2"), ("cash_v", "n1"), ("sti_v", "n1"), ("debt_v", "n1"),
                                                       ("lease_v", "n1"), ("inv_v", "n1"), ("nci_v", "n1"), ("adv_v", "n1"), ("dps_tgt", "n2"))]
             + [[f"@DCF!A{DK[k]}", f"@DCF!B{DK[k]}|n1", "", ""] for k in ("nc", "e", "dd", "bx")]},
    {"type": "table", "caption": "上檔三段歸因與倍數", "head": ["項目", "數值"],
     "rows": [[va(k), vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("pd2", "n2"), ("mul", "x1"), ("eb", "n1"), ("pec", "x1"), ("pe2", "x1"), ("pe", "x1"), ("pe1", "x1"), ("pe0", "x1"),
                                                  ("nc", "n2"), ("ncs", "p1"), ("wk", ""))]},
    {"type": "table", "collapse": True, "summary": "展開：同業 EV/EBITDA 與相對倍數係數", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!I3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"I{inr(k)}")] for k in ("evm_lges", "evm_sdi", "evm_pana", "ev_med", "rel_k")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與目標價規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_dcf", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n3"), ("t_tgt", "n2"), ("payout", "p0"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RV0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "opex", "txc", "op", "opm", "nonop", "pbt", "tax", "nci", "ni", "nim", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opm", "nim", "nig", "rp"}
def fm(k): return "p1" if k in PCT else "n2" if k in ("eps", "sh") else "n0" if k in ("ship", "rtv") else "n3" if k in ("hum", "rtx") else "n1"
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（十億人民幣）× 情境 A／B／C 與營業利益率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s, "C"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B", "C"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 核心營業利益率（右軸）。FY2023–FY2025 為實績，FY2026 為前三季實績加第四季假設，之後三情境分化。"},
    {"type": "note", "parts": ["會計口徑：中國企業會計準則合併報表（GAAP 口徑，未做 Non-GAAP 調整）。營業利益為「核心」口徑：會計上的營業利潤扣除財務收支（淨利息收入）、投資收益與公允價值變動，這些項目列在業外。淨利為歸屬母公司。FY2023 為隔年年報的重編數。"]},
    {"type": "table", "caption": "標準損益表（中國企業會計準則；十億人民幣，每股盈餘為人民幣）：FY2023–FY2025 實績、FY2026 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + fm(k) for c in STD] for k in STDROWS]},
    {"type": "table", "caption": "毛利依分部拆分（情境 B；十億人民幣）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[1:]],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + fm(k) for c in STD[1:]] for k in ("gp_pw", "gp_es", "gp_mt", "gp_mo", "ebitda")]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（十億人民幣）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（核心；十億人民幣）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "營業利益率", "fmt": "p1", "rows": {s: pl("opm", s, "F") for s in "ABC"}},
                 {"name": "每股盈餘（人民幣）", "fmt": "n2", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣股利（十億人民幣；收支關卡用）", "fmt": "n0", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流與股東回饋（十億人民幣）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['fcfad']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n1"] * len(STD[3:])}}]}

def ffmt(f):
    return "n0" if f.startswith("ship") or f.startswith("rt_fy") else "p1"
FAMS = [(f, ffmt(f)) for f, _ in M.FAMS]
def prm(keys):
    return {"type": "table", "caption": "有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]}
drivers = {"id": "drivers", "title": "驅動因子：分部成長與毛利率、實體 AI 電池子列 → 營收 → 營業利益", "blocks": [
    {"type": "theme", "title": "動力電池系統之下的實體 AI 子列（十億人民幣）與合併毛利率（情境 B）：FY2027–FY2032", "x": f"@PL!G{B['hdr']}:L{B['hdr']}", "fmt": "n2", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "G"), "color": c} for k, c in (("hum", "#b4472f"), ("rtx", "#0b7a80"))],
     "lines": [{"name": [f"@PL!A{B['gm']}"], "y": pl("gm", "B", "G"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝人形機器人電池與美國 Robotaxi 電池兩條命題子列（規模以十億人民幣計，相對合併營收極小）；折線＝合併毛利率（右軸）。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fmt}", f"@In!E{inr(f + '_scn')}|{fmt}", f"@In!F{inr(f + '_scn')}|{fmt}"] for f, fmt in FAMS]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "分部營收推導（情境 B；十億人民幣）：動力電池（既有＋兩條命題子列）＋其他四個分部 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rowgen": {"sheet": "PL", "rows": f"{B['c_pwl']}-{B['gr']}", "cols": ["A"] + STD, "fmts": [""] + ["n1"] * len(STD),
                "row_fmt": {str(B["gr"]): {c: "p1" for c in STD}, str(B["hum"]): {c: "n3" for c in STD}, str(B["rtx"]): {c: "n3" for c in STD}}}},
    {"type": "table", "caption": "實體 AI 子列推導（情境 B）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + fm(k) for c in STD[3:]] for k in ("ship", "rp", "hum", "rtv", "rtx")]},
    {"type": "h3", "text": "一、分部成長（情境 B）"},
    prm([(f"{fam}_{k}_B", "p0") for fam in ("gh2", "gnx", "glt") for k, _ in SEGS] + [("tail_ev", "p0")]),
    {"type": "h3", "text": "二、分部毛利率與損益結構"},
    prm([(f"{fam}_{k}_B", "p1") for fam in ("gmn", "gml") for k, _ in SEGS] + [("q4gm_B", "p1"), ("q4ox", "p1"), ("opex_r", "p1"), ("tx_pass_B", "p0"), ("ct_sur", "n2"), ("dom_sh", "p0"), ("exp_sh", "p0"), ("nonop_q4", "n1"), ("nonop_run", "n1"), ("tax_w", "p1"), ("nci_k", "p1")]),
    {"type": "h3", "text": "三、實體 AI 電池（命題子列）"},
    prm([("hum_kwh", "n2"), ("hum_usd", "n0"), ("shr_hum_B", "p1"), ("ramp_fy27", "p0"), ("rt_kwh", "n0"), ("rt_usd", "n0"), ("shr_rt_B", "p1"), ("fx_usd", "n3")]),
    {"type": "h3", "text": "四、全公司（現金流、資產負債、折現、倍數）"},
    prm([("da_fy26", "n1"), ("capex_fy26", "n1"), ("dwc_fy26", "n1"), ("fc_da", "p1"), ("cx_near", "p1"), ("cx_long", "p1"), ("fc_wc", "p0"), ("payout", "p0"), ("cash_x", "n1"), ("inv_v", "n1"),
         ("beta", "n3"), ("erp", "p1"), ("g_cap", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("w_dcf", "p0"), ("ev_med", "n2"), ("rel_k", "n3")]),
    {"type": "table", "collapse": True, "summary": "展開：實績、基期與固定輸入", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag"] for k in (["act_h1_pw", "act_h1_es", "act_h1_mt", "act_h1_rev", "act_h1_mo", "h2b_pw", "h2b_es", "h2b_mt", "h2b_mo",
              "act_9m_rev", "act_q3_rev", "q4b_rev", "act_9m_gp", "act_9m_op", "act_9m_nonop", "act_9m_pbt", "act_9m_tax", "act_9m_nci", "act_9m_ni", "div_fy26",
              "cash_v", "sti_v", "debt_v", "lease_v", "adv_v", "nci_v", "sh_out", "rf", "crp", "kd", "dps_tgt"])]
             + [[il(k), iv(k, "p1"), f"@In!G{inr(k)}|tag"] for k in ("mn_sh", "ct_27", "ct_28", "rb_lost")]}]}

RE = wb["對帳"]
RE2 = find(RE, "實體 AI 分部比重", exact=False)
recon = {"id": "recon", "title": "對帳：資料商共識、官方分部與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{find(RC, '2026 年第四季營收（模型 B）vs 2025', exact=False)}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1", ""]}},
    {"type": "table", "caption": "官方分部（按產品營收；十億人民幣）與分部對帳", "head": [f"@Q!{c}2" for c in "ABCDEFG"],
     "rowgen": {"sheet": "Q", "rows": f"{QP}-{find(Q, '檢查：分部營收合計', exact=False)}", "cols": list("ABCDEFG"), "fmts": [""] + ["n1"] * 5 + ["tag"]}},
    {"type": "table", "caption": "分部毛利率", "head": [f"@Q!{c}2" for c in "ABCDEF"],
     "rowgen": {"sheet": "Q", "rows": f"{QG}-{QGE}", "cols": list("ABCDEF"), "fmts": [""] + ["p1"] * 5}},
    {"type": "note", "parts": [f"@Q!A{find(Q, '註：', exact=False)}"]},
    {"type": "table", "caption": f"@對帳!A{RE2}", "head": [f"@對帳!{c}{RE2 + 1}" for c in "ABC"],
     "rowgen": {"sheet": "對帳", "rows": f"{RE2 + 2}-{RE.max_row - 1}", "cols": ["A", "B", "C"], "fmts": ["", "p2", ""]}},
    {"type": "note", "parts": [f"@對帳!A{RE.max_row}"]},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（人形出貨、Robotaxi 新增車輛、電池容量與單價）", "head": [f"@對帳!{c}2" for c in "ABCGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE2 - 2}", "cols": ["A", "B", "C", "G", "I"], "fmts": ["", "", "", "tag", ""]}}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價與倍數的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n2"), ("rf", "p2"), ("evm_lges", "n2"), ("evm_sdi", "n2"), ("evm_pana", "n2"), ("cons_rev27", "n1"), ("cons_ni27", "n1"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。歷史財務主來源為公司年度業績公告、年報與第三季報告；半年報分部數字為新聞轉述。"]},
    {"type": "h3", "text": "「未取得」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：標為「未取得」的項目", "sheets": {"In": ["B", "I"], "Hist": ["A", "F"], "Q": ["A"], "對帳": ["A", "C"]}, "empty": "沒有標為未取得的項目。"}]}

cfg = {"company": "寧德時代", "ticker": "300750.SZ", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "電池恢復課稅、出口退稅取消與價格競爭之後留得住多少利潤，儲能能否持續高成長，以及這些能否支持現價；人形機器人與 Robotaxi 電池對結論有多重要",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：儲能放量、毛利率守住）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（保守：成長放緩、毛利率下滑）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
