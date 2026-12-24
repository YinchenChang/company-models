# 產生 physical_ai/nachi/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/nachi/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/nachi/html.json
import glob, json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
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

PREF = dict(s_tool="營收：工具", s_mach="營收：工作機械", s_robo="營收：ロボット", seg_mt="營收：機械工具事業（報告分部）", s_bear="營收：ベアリング", s_hydr="營收：油圧機器",
            s_carh="營收：カーハイドロリクス", seg_pt="營收：部品事業（報告分部）", s_stel="營收：特殊鋼", s_misc="營收：その他（", seg_ot="營收：その他の事業（報告分部）",
            rev="營收（合併）", chk1="檢查：分部合計 − 合併營收", chk2="檢查：產品子列合計 − 分部合計", gr="營收年增率", cogs="營業成本", gp="毛利", gm="毛利率", sga="銷售及管理費用",
            opex="營業費用（", op="營業利益", opm="營業利益率", op_mt="分部營業利益：機械工具事業", op_pt="分部營業利益：部品事業", op_ot="分部營業利益：その他の事業", op_adj="分部營業利益調整額",
            fin="業外：", ord="經常利益", ext="特別損益淨額", pbt="稅前利益", tax="所得稅", cont="稅後淨利（含非支配）", nci="非支配股東損益", ni="稅後淨利（歸屬母公司）", nim="淨利率",
            sh="平均股數", eps="EPS（基本", nig="淨利年增率", da="折舊攤銷", cx="資本支出", dwc="營運資金增加", fcff="FCFF（", div="股利", fcfad="自由現金流扣股利",
            instg="參考：全球工業機器人裝機年增", robsh="參考：機器人占合併營收", robop="參考：機器人占合併營業利益")
EXACT = {"rev", "gr", "cogs", "gp", "gm", "sga", "op", "opm", "ord", "pbt", "tax", "nci", "nim", "nig", "da", "cx", "dwc", "div", "ext"}
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = dict(hdr=h + 1, **{k: find(P, t, h, exact=(k in EXACT)) for k, t in PREF.items()})
B = PR["B"]
YC = "CDEFGHIJKL"   # PL：C＝FY2023 … L＝FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VR = {k: find(V, t, exact=False) for k, t in dict(
    dcfr="DCF 情境價值推到目標時點", cu="Comparable（未調整）", ca="Comparable（相對倍數調整後，進加權）", tps="各情境目標價", tp="加權目標價（日圓）",
    dcf="DCF 目標價（情境加權）", cmp="Comparable 目標價（情境加權，進加權）", cons="市場共識目標價", px="現價（In 頁 px）", up="上檔空間", rt="估值評等（只看上檔空間）",
    gate="收支關卡：", gj="入不敷出判定", rec="投資建議", dist="距最近級距邊界", bnd="翻轉目標價", a1="上檔三段歸因：DCF 貢獻", a2="上檔三段歸因：未調整 Comparable 貢獻",
    a3="上檔三段歸因：相對倍數調整貢獻", pd2="期間：持有", wk="WACC／ke／g／RONIC", pe="隱含前瞻 P/E", pe1="現價 ÷ 情境 B FY2027 EPS", pe2="現行前瞻 P/E（現價",
    pb="現價 ÷ 每股淨資產", tvb="DCF 終值占 EV（情境 B）", rob1="實體 AI 分部（機器人）占 FY2026 合併營收", rob2="實體 AI 分部（機器人）占估值比重",
    mt="機械工具事業占情境 B", pt="部品事業占情境 B", g1="同業子群中位數：機器人與 FA", g2="同業子群中位數：軸承與線性", y27="年度口徑對照：Comparable", y27t="年度口徑對照：用 FY2027", m7="同業挑法對照").items()}
VR["gj"] = find(V, "入不敷出判定")
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")

DB = find(D, "情境 B（基準）")
DK = {k: find(D, t, exact=False) for k, t in dict(ke="ke（股權成本）", e="股權市值 E", dd="負債 D", kd="稅後 kd", wacc="WACC", g="永續成長率 g", ronic="RONIC", nc="淨現金與投資（2026-08-31）＝").items()}
DT = dict(pvx="明確期現值合計", tv="終值（FY2032 年底", pvtv="終值現值", ev="企業價值 EV", eq="股權價值", psv="每股價值（評價日）", d12="DCF 情境價值推到目標時點", tvsh="終值占 EV", alt="終值替代法")
DA, DC = find(D, "情境 A（樂觀）"), find(D, "情境 C（保守）")
DBR = {k: find(D, t, DB, exact=False) for k, t in DT.items()}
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
def small(rs): return [r for r in rs if abs(SE.cell(r, 5).value) < 0.1]
def main_tor(side, rs):
    if big(rs):
        return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（變動達兩位數百分比的案例）", rows=",".join(map(str, big(rs))))
    return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（沒有變動達兩位數百分比的案例；列出影響最大者）", rows=",".join(map(str, sorted(rs, key=lambda r: -abs(SE.cell(r, 5).value))[:1])))
sens_blocks = [main_tor("低", lo), main_tor("高", hi),
               {"type": "note", "parts": ["@Sens!A1"]},
               {"type": "kv", "items": [["@Sens!A2", "@Sens!B2|n0"], ["@Sens!C2", "@Sens!D2|n0"], ["@Sens!A4", "@Sens!D4"], ["@Sens!A3", "@Sens!D3"]]}]
if oth:
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、終值替代法", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in small(rs) if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True,
                                summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（加權目標價、DCF 目標價與估值評等）",
                    "head": [f"@Sens!{c}{SH}" for c in "ABDEFGH"],
                    "rowgen": {"sheet": "Sens", "rows": f"{SH + 1}-{s_end}", "cols": ["A", "B", "D", "E", "F", "G", "H"], "fmts": ["", "", "n0", "sp1", "n0", "sp1", ""]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n0"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [f"@Val!A{VR['dcf']}", vv("dcf", "B", "n0"), ""],
                  [f"@Val!A{VR['cmp']}", vv("cmp", "B", "n0"), ""],
                  [il("px"), iv("px", "n0"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等 ", vv("rt"), "；收支關卡", vv("gj"), "。上檔主要來自折現現金流：負債占資本約一半使折現率只有 ", f"@DCF!B{DK['wacc']}|p1", "，終值占企業價值 ", vv("tvb", "B", "p0"),
                 "；只看同業倍數時為 ", vv("cmp", "B", "n0"), " 日圓，只看保守情境時為 ", vv("tps", "D", "n0"), " 日圓。機器人只占營收 ", vv("rob1", "B", "p0"), "，評等由全公司利益率與折現率決定。"]}

thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：機械工具與部品的邊際營業利益率（", iv("mm_mt", "p0"), "、", iv("mm_pt", "p0"), "）、折現率（", f"@DCF!B{DK['wacc']}|p2", "）、同業前瞻本益比中位數（", iv("pe_med", "n1"),
         " 倍）；機器人份額與價格年變化（情境 B ", iv("shr_B", "p0"), "）不是承重項。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8", " ", "@README!A4"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n0"), " 日圓（DCF ", vv("dcf", "B", "n0"), "、Comparable ", vv("cmp", "B", "n0"), "），對現價 ", iv("px", "n0"), " 日圓上檔 ", vv("up", "B", "sp1"),
         "，投資建議", vv("rec"), "；賣方平均目標價 ", iv("cons_tp", "n0"), " 日圓（決算前，只作對照）。"],
        ["多角化：機器人占 FY2026 公司計畫營收 ", vv("rob1", "B", "p1"), "、占估值約 ", vv("rob2", "B", "p1"), "（推估）；部品事業占情境 B 次年度分部營業利益 ", vv("pt", "B", "p0"),
         "、機械工具事業 ", vv("mt", "B", "p0"), "。"],
        ["盈利回升：FY2026 公司計畫營收 ", f"@PL!F{B['rev']}|n1", " 十億日圓、營業利益 ", f"@PL!F{B['op']}|n1", "（營業利益率 ", f"@PL!F{B['opm']}|p1",
         "），FY2025 實績營業利益 ", f"@PL!E{B['op']}|n1", "、FY2024 ", f"@PL!D{B['op']}|n1", "。"],
        ["折現率是最大的不確定來源：折現率只有 ", f"@DCF!B{DK['wacc']}|p2", "，與永續成長率 ", f"@DCF!B{DK['g']}|p2", " 相差不到兩個百分點；折現率提高的案例與反解見敏感度與反向檢驗兩章。現價為每股淨資產的 ",
         vv("pb", "B", "n2"), " 倍。"],
        "@README!A6"]},
    {"type": "h3", "text": "範圍與多角化說明"},
    {"type": "note", "parts": ["@README!A7"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "四個目標價與現價（日圓；豎線＝現價）", "fmt": "n0",
     "items": [{"label": f"@Val!A{VR['dcf']}", "value": vv("dcf"), "series": 1}, {"label": f"@Val!A{VR['cmp']}", "value": vv("cmp"), "series": 2},
               {"label": f"@Val!A{VR['tp']}", "value": vv("tp"), "series": 0}, {"label": f"@Val!A{VR['cons']}", "value": vv("cons"), "series": 1}],
     "ref": {"label": il("px"), "value": iv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("dcf", "n0"), ("cmp", "n0"), ("tp", "n0"), ("cons", "n0"), ("px", "n0"), ("up", "sp1"), ("rt", ""), ("gj", ""), ("rec", ""), ("dist", "n1"), ("bnd", ""))]},
    {"type": "note", "parts": ["估值邊界：", "@README!A5", "。只看保守情境時情境目標價為 ", vv("tps", "D", "n0"), " 日圓；同業倍數的分子為同一日收盤、分母為各同業在本專案模型的次年度每股盈餘（同口徑，不是賣方共識），取用年度 FY2027。"]},
    {"type": "table", "caption": "情境目標價（日圓）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3", "@Val!E3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['dcfr']}-{VR['tps']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n0", "n0", "n0", "n0"]}},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "DCF 彙總（十億日圓；每股為日圓）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("ev", "n1"), ("eq", "n1"), ("psv", "n0"), ("d12", "n0"), ("tvsh", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：DCF 其他項目與折現率組成", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n1"), ("tv", "n1"), ("pvtv", "n1"), ("alt", "n0"))]
             + [[il(k), iv(k, f), "", ""] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("sh_v", "n3"), ("cash_v", "n1"), ("debt_v", "n1"), ("inv_v", "n1"), ("inv_k", "n2"), ("mi_v", "n1"))]
             + [[f"@DCF!A{DK['nc']}", f"@DCF!B{DK['nc']}|n1", "", ""], [f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n1", "", ""], [f"@DCF!A{DK['dd']}", f"@DCF!B{DK['dd']}|n1", "", ""]]},
    {"type": "table", "caption": "上檔三段歸因、倍數與多角化比重", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("y27", "n0"), ("y27t", "n0"), ("m7", "n0"), ("pd2", "n2"), ("pe", "x1"), ("pe1", "x1"), ("pe2", "n2"), ("pb", "n2"), ("tvb", "p1"),
                                                             ("rob1", "p1"), ("rob2", "p1"), ("mt", "p1"), ("pt", "p1"), ("wk", ""))]},
    {"type": "table", "collapse": True, "summary": "展開：同業前瞻 P/E、中位數與子群", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}")] for k in ("pe_fanuc", "pe_nab", "pe_nsk", "pe_thk", "pe_nidec", "pe_smc", "pe_sha", "pe_med", "w_fa", "pe_self")]
             + [[f"@Val!A{VR[k]}", vv(k, "B", "n2"), "", f"@Val!F{VR[k]}"] for k in ("g1", "g2")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與目標價規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_dcf", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n2"), ("t_tgt", "n2"), ("dps_tgt", "n0"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。折現率調整一列的讀法：基準折現率加上反解值，就是現價隱含的折現率。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RV0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "fin", "ord", "ext", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opm", "nim", "nig"}
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（十億日圓）× 情境 A／B／C 與營業利益率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 營業利益率（右軸）。FY2023–FY2025 實績、FY2026 公司計畫三情境相同（十一月期），分化從 FY2027 開始。"},
    {"type": "note", "parts": ["會計口徑：日本基準（公司法定財報準則），即 GAAP 口徑，未做 Non-GAAP 調整；十一月期，FY2026 為二〇二六年十一月期。營業利益為毛利減銷售及管理費用（公司口徑）；經常利益與特別損益為日本基準特有的列。FY2026 的毛利與銷管拆分為假設值，營業利益以下為公司計畫。"]},
    {"type": "table", "caption": "標準損益表（日本基準／GAAP 口徑；十億日圓，EPS 為日圓）：FY2023–FY2025 實績、FY2026 公司計畫、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + ("p1" if k in PCT else "n0" if k == "eps" else "n2" if k == "sh" else "n1") for c in STD] for k in STDROWS]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（十億日圓）", "fmt": "n1", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（十億日圓）", "fmt": "n1", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "營業利益率", "fmt": "p1", "rows": {s: pl("opm", s, "F") for s in "ABC"}},
                 {"name": "EPS（日圓）", "fmt": "n0", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣股利（十億日圓；收支關卡用）", "fmt": "n1", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流與股東回饋（十億日圓）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['fcfad']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n1"] * len(STD[3:])}}]}

SCN_FAM = [(f"inst_fy{y}", "n0") for y in ("26", "27", "28", "29", "30", "31", "32")] + [("shr", "p1"), ("rcyc", "p1"), ("gmtn", "p1"), ("gmtl", "p1"), ("gptn", "p1"), ("gptl", "p1"), ("gotn", "p1"), ("gotl", "p1"), ("madj", "p1")]
def rng_tab(cap, keys):
    return {"type": "table", "caption": cap, "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]}
drivers = {"id": "drivers", "title": "驅動因子：機器人（線層級裝機 × 份額）與其他產品線 → 分部營收 → 分部營業利益", "blocks": [
    {"type": "theme", "title": "營收依產品子列堆疊（十億日圓）與機器人占比：FY2026–FY2032（情境 B）", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("s_robo", "#b4472f"), ("s_tool", "#0b7a80"), ("s_mach", "#3fa3a8"), ("s_bear", "#6fc7cb"), ("s_hydr", "#a8dcde"),
                                                                                         ("s_carh", "#c9c9c9"), ("s_stel", "#8a8c8c"), ("s_misc", "#5a5c5c"))],
     "lines": [{"name": [f"@PL!A{B['robsh']}"], "y": pl("robsh", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝八條產品子列（紅色＝機器人，命題模組），合計等於三個報告分部與合併營收；折線＝機器人占合併營收（右軸）。FY2026 為公司計畫。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"] for f, fm in SCN_FAM]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "分部營收推導（情境 B；十億日圓）：產品子列 → 三個報告分部 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['s_tool']}-{B['gr']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n1"] * len(STD[3:]), "row_fmt": {str(B["gr"]): {c: "p1" for c in STD[3:]}}}},
    {"type": "table", "caption": "機器人命題模組與分部營業利益（情境 B）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[4:]],
     "rows": [[f"@PL!A{B['instg']}"] + [f"@PL!{c}{B['instg']}|p1" for c in STD[4:]], [f"@PL!A{B['s_robo']}"] + [f"@PL!{c}{B['s_robo']}|n1" for c in STD[4:]],
              [f"@PL!A{B['robsh']}"] + [f"@PL!{c}{B['robsh']}|p1" for c in STD[4:]], [f"@PL!A{B['robop']}"] + [f"@PL!{c}{B['robop']}|p1" for c in STD[4:]]]
             + [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|n1" for c in STD[4:]] for k in ("op_mt", "op_pt", "op_ot", "op")]},
    {"type": "h3", "text": "一、機器人（命題模組；線層級裝機年增 × 份額與價格）"},
    rng_tab("有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", (("shr_B", "p1"), ("rcyc_B", "p1"), ("g_anc", "p0"))),
    {"type": "h3", "text": "二、其他產品線（工具、工作機械、軸承、油壓、特殊鋼）"},
    rng_tab("有敏感度區間的參數", (("gmtn_B", "p1"), ("gmtl_B", "p1"), ("gptn_B", "p1"), ("gptl_B", "p1"), ("gotn_B", "p1"), ("gotl_B", "p1"))),
    {"type": "h3", "text": "三、損益結構與全公司（利益率、現金流、折現）"},
    rng_tab("有敏感度區間的參數", (("mm_mt", "p0"), ("mm_pt", "p0"), ("mm_ot", "p0"), ("madj_B", "p1"), ("gm_fy26", "p1"), ("sga_el", "n2"), ("nci_fc", "n1"), ("extr_fy26", "n1"), ("nonop", "n1"), ("extr_fc", "n1"),
                         ("tax_w", "p0"), ("fc_da", "p1"), ("fc_cx", "p1"), ("fc_wc", "p0"), ("pay_r", "p0"), ("lease_v", "n1"), ("inv_k", "n2"), ("beta", "n3"), ("erp", "p1"), ("g_cap", "p1"),
                         ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("w_dcf", "p0"), ("pe_med", "n2"), ("w_fa", "p0"))),
    {"type": "table", "collapse": True, "summary": "展開：FY2026 公司計畫（固定輸入）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag"] for k in ("guid_tool", "guid_mach", "guid_robo", "guid_bear", "guid_hydr", "guid_carh", "guid_stel", "guid_misc", "guid_rev",
                                                                   "guid_op_mt", "guid_op_pt", "guid_op_ot", "guid_op", "guid_ord", "guid_ni", "guid_eps", "guid_da", "guid_cx", "divd_fy26")]}]}

thesis["blocks"].insert(0, dict(pl_sec["blocks"][0]))
RE = wb["對帳"]
QS = find(Q, "機械工具事業 營收"); QE = find(Q, "機器人占合併營收")
RE_END = find(RE, "多角化說明", exact=False) - 2
MD = find(RE, "多角化說明", exact=False)
recon = {"id": "recon", "title": "對帳：公司計畫、共識、分部與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{find(RC, '加權目標價 vs 賣方平均目標價')}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1", ""],
                "row_fmt": {str(find(RC, "加權目標價 vs 賣方平均目標價")): {c: "n0" for c in "BCD"}}}},
    {"type": "table", "caption": "官方分部與產品子列：實績與公司計畫（十億日圓）", "head": [f"@Q!{c}2" for c in "ABCDEF"],
     "rowgen": {"sheet": "Q", "rows": f"{QS}-{QE}", "cols": ["A", "B", "C", "D", "E", "F"], "fmts": ["", "n1", "n1", "n1", "n1", "tag"],
                "row_fmt": {str(QE): {c: "p1" for c in "BCDE"}}}},
    {"type": "note", "parts": [f"@Q!A{find(Q, '註：', exact=False)}"]},
    {"type": "table", "caption": "多角化說明：實體 AI 分部（機器人）比重", "head": ["項目", "數值", "說明"],
     "rows": [[f"@對帳!A{MD + i}", f"@對帳!C{MD + i}" + ("|p1" if i <= 3 else ""), f"@對帳!I{MD + i}"] for i in (1, 2, 3, 4)]},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（工業機器人）", "head": [f"@對帳!{c}2" for c in "ABCGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE_END}", "cols": ["A", "B", "C", "G", "I"], "fmts": ["", "", "", "tag", ""]}}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價與倍數的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n0"), ("rf", "p2"), ("pe_self", "n2"), ("cons_tp", "n0"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未取得」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：標為「未取得」的項目", "sheets": {"In": ["B"], "Hist": ["A"], "Q": ["A"], "對帳": ["A", "C"]}, "empty": "沒有標為未取得的項目。"}]}

cfg = {"company": "不二越 Nachi-Fujikoshi", "ticker": "6474.T", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "全公司營業利益率回升能否支持高於現價的目標價；機器人（實體 AI 分部）對結論有多重要",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：機器人裝機取線模型高情境、份額回升、利益率再改善）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（保守：機器人循環下行、汽車產線投資回落、利益率回落）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
