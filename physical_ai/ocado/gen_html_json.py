# 產生 physical_ai/ocado/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/ocado/gen_html_json.py [成品 xlsx]（預設 dist/ 內最新的 xlsx）→ physical_ai/ocado/html.json
import glob, json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
X = sys.argv[1] if len(sys.argv) > 1 else sorted(glob.glob(os.path.join(HERE, "dist", "*.xlsx")))[-1]
wb = openpyxl.load_workbook(X, data_only=True)
P, V, I, D, SE, RC, H = wb["PL"], wb["Val"], wb["In"], wb["DCF"], wb["Sens"], wb["Recon"], wb["Hist"]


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

PREF = dict(mod="平均在線模組數", modg="模組數年增", mktg="參考：線 3 AS/RS 市場年增", fee="每模組技術營收", ts_rec="技術解決方案：經常性營收", ts_cls="技術解決方案：關閉補償營收",
            seg_ts="營收：技術解決方案（報告分部）", seg_log="營收：物流（報告分部）", rev="營收（合併）", chk1="檢查：分部合計 − 合併營收", chk2="檢查：技術解決方案子列合計",
            gr="營收年增率", cogs="營業成本（", gp="毛利（", gm="毛利率（", opex="營業費用（", op="營業利益（", opm="營業利益率", eb_ts="分部調整後 EBITDA：技術解決方案",
            eb_log="分部調整後 EBITDA：物流", tsm="技術解決方案 EBITDA 率", fin="業外：淨財務費用", asc="業外：關聯企業損益", adj="業外：調整項目", oth="其他收入淨額",
            pbt="稅前利益", tax="所得稅", ni="稅後淨利", nim="淨利率", sh="平均股數", eps="EPS（基本", nig="淨利年增率", da="折舊攤銷", cx="資本支出", ncrev="非現金營收",
            dwc="營運資金增加", rest="重組現金支出", nopat="NOPAT", fcff="FCFF（", gate="自由現金流扣股利", gate2="參考：自由現金流扣淨財務費用", tsshr="參考：技術解決方案占合併營收", tsebshr="參考：技術解決方案占分部 EBITDA")
EXACT = {"rev", "gr", "opm", "pbt", "tax", "ni", "nim", "nig", "da", "cx", "nopat"}
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = dict(hdr=h + 1, **{k: find(P, t, h, exact=(k in EXACT)) for k, t in PREF.items()})
B = PR["B"]
YC = "CDEFGHIJKL"   # PL：C＝FY2023 … L＝FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VR = {k: find(V, t, exact=False) for k, t in dict(
    dcfr="DCF 情境價值推到目標時點", evts="Comparable 組成：技術解決方案 EV", evlg="Comparable 組成：物流 EV", ocr="Comparable 組成：Ocado Retail", nd="Comparable 組成：FY2026 年底淨負債",
    cu="Comparable（未調整）", ca="Comparable（相對倍數調整後，進加權）", tps="各情境目標價", tp="加權目標價（便士）",
    dcf="DCF 目標價（情境加權）", cmp="Comparable 目標價（分部 EV 加總", cons="市場共識目標價", px="現價（In 頁 px", up="上檔空間", rt="估值評等（只看上檔空間）",
    gate="收支關卡：", gate2="參考：扣利息與租賃本金後", gj="入不敷出判定", rec="投資建議", dist="距最近級距邊界", bnd="翻轉目標價", a1="上檔三段歸因：DCF 貢獻", a2="上檔三段歸因：未調整 Comparable 貢獻",
    a3="上檔三段歸因：相對倍數調整貢獻", pd2="期間：持有", wk="WACC／ke／g／RONIC", mcap="市值（現價", evnow="現行 EV", impl="現價隱含技術解決方案", evm="同業 EV ÷ 營收中位數",
    rel="現價隱含倍數 ÷ 同業中位數", g1="同業子群中位數（純展示）：高倍數", g2="同業子群中位數（純展示）：系統整合", tvb="DCF 終值占 EV（情境 B）",
    ts1="實體 AI 分部（技術解決方案）占 FY2025", ts2="實體 AI 分部（技術解決方案）占 FY2027", ts3="實體 AI 分部（技術解決方案）占估值", ts4="技術解決方案占情境 B FY2027 分部 EBITDA",
    ocrs="Ocado Retail 持股占加權目標價").items()}
VR["gj"] = find(V, "入不敷出判定")
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")

DB = find(D, "情境 B（基準）")
DK = {k: find(D, t, exact=False) for k, t in dict(ke="ke（股權成本）", e="股權市值 E", dd="負債 D", kd="稅後 kd", wacc="WACC", g="永續成長率 g", ronic="RONIC", nc="淨現金與投資（2025-11-30）＝").items()}
DT = dict(pvx="明確期現值合計", tv="終值（FY2032 年底", pvtv="終值現值", ev="企業價值 EV", eq="股權價值", psv="每股價值（評價日", d12="DCF 情境價值推到目標時點", tvsh="終值占 EV", alt="終值替代法", ncl="對照：DCF 情境價值不夾值")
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
               {"type": "kv", "items": [["@Sens!A2", "@Sens!B2|n1"], ["@Sens!C2", "@Sens!D2|n1"], ["@Sens!A4", "@Sens!D4"], ["@Sens!A3", "@Sens!D3"]]}]
if oth:
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、終值替代法、DCF 不夾值", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in small(rs) if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True,
                                summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（加權目標價、DCF 目標價與估值評等；便士）",
                    "head": [f"@Sens!{c}{SH}" for c in "ABDEFGH"],
                    "rowgen": {"sheet": "Sens", "rows": f"{SH + 1}-{s_end}", "cols": ["A", "B", "D", "E", "F", "G", "H"], "fmts": ["", "", "n1", "sp1", "n1", "sp1", ""]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n0"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [f"@Val!A{VR['dcf']}", vv("dcf", "B", "n0"), ""],
                  [f"@Val!A{VR['cmp']}", vv("cmp", "B", "n0"), ""],
                  [il("px"), iv("px", "n1"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等", vv("rt"), "；收支關卡", vv("gj"), "。現價隱含技術解決方案企業價值約為營收的 ", vv("impl", "B", "n1"), " 倍，同業中位數 ", vv("evm", "B", "n1"),
                 " 倍；依模組數成長與成本節省推得的加權目標價為 ", vv("tp", "B", "n0"), " 便士，其中 Ocado Retail 持股約占每股 ", vv("ocrs", "B", "n0"), " 便士。"]}

thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：模組數成長（情境 B FY2027 ", iv("mg_fy27_B", "p0"), "，其後落後線層級 AS/RS 市場）、FY2027 技術解決方案 EBITDA 率（", iv("tsm_fy27_B", "p0"), "）、同業企業價值 ÷ 營收中位數（",
         iv("ev_med", "n2"), " 倍）與折現率（", f"@DCF!B{DK['wacc']}|p1", "）。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8", " ", "@README!A4"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n0"), " 便士（DCF ", vv("dcf", "B", "n0"), "、Comparable ", vv("cmp", "B", "n0"), "），對現價 ", iv("px", "n1"), " 便士上檔 ", vv("up", "B", "sp1"),
         "，投資建議", vv("rec"), "；賣方平均目標價 ", iv("cons_tp", "n0"), " 便士（只作對照）。"],
        ["市場定價：扣除物流與 Ocado Retail 持股後，現價隱含技術解決方案企業價值為 FY2026 指引營收的 ", vv("impl", "B", "n1"), " 倍，是同業中位數的 ", vv("rel", "B", "n1"),
         " 倍；高倍數子群 ", vv("g1", "B", "n1"), " 倍、系統整合與硬體子群 ", vv("g2", "B", "n1"), " 倍。"],
        ["多角化與合資：技術解決方案占 FY2025 營收 ", vv("ts1", "B", "p0"), "、占情境 B 次年度分部 EBITDA ", vv("ts4", "B", "p0"), "；Ocado Retail 為關聯企業，不併入營收，持股價值約每股 ",
         vv("ocrs", "B", "n0"), " 便士。"],
        ["現金流：收支關卡採同專案統一口徑（自由現金流扣股利；本公司不配息），情境 B 五年合計 ", vv("gate", "C", "n1"), " 百萬英鎊，判定", vv("gj"),
         "。較嚴口徑（再扣淨財務費用與租賃本金）只作參考、不進判定：情境 B 五年合計 ", vv("gate2", "C", "n1"), " 百萬英鎊，FY2027 單年 ", f"@PL!G{B['gate2']}|n0",
         "，公司稱該年全年轉正；兩者差額是利息與租賃本金，表示營運現金流足以支付資本支出，但利息與租賃本金仍靠既有現金或再融資。"],
        "@README!A6"]},
    {"type": "h3", "text": "範圍、多角化與合資說明"},
    {"type": "note", "parts": ["@README!A7"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "四個目標價與現價（便士；豎線＝現價）", "fmt": "n0",
     "items": [{"label": f"@Val!A{VR['dcf']}", "value": vv("dcf"), "series": 1}, {"label": f"@Val!A{VR['cmp']}", "value": vv("cmp"), "series": 2},
               {"label": f"@Val!A{VR['tp']}", "value": vv("tp"), "series": 0}, {"label": f"@Val!A{VR['cons']}", "value": vv("cons"), "series": 1}],
     "ref": {"label": il("px"), "value": iv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("dcf", "n1"), ("cmp", "n1"), ("tp", "n1"), ("cons", "n1"), ("px", "n1"), ("up", "sp1"), ("rt", ""), ("gj", ""), ("rec", ""), ("dist", "n1"), ("bnd", ""))]},
    {"type": "note", "parts": ["估值邊界：", "@README!A5", "。DCF 每股價值以零為下限（股權價值為負時取零），不夾值的對照見 DCF 彙總展開表與敏感度。同業倍數取自本專案另一模型的同一收盤日計算，取用年度 FY2027。"]},
    {"type": "table", "caption": "情境目標價與 Comparable 組成（便士；組成為百萬英鎊）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3", "@Val!E3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['dcfr']}-{VR['tps']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n0", "n0", "n0", "n0"]}},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "DCF 彙總（百萬英鎊；每股為便士）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("ev", "n1"), ("eq", "n1"), ("psv", "n1"), ("d12", "n1"), ("tvsh", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：DCF 其他項目與折現率組成", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n1"), ("tv", "n1"), ("pvtv", "n1"), ("alt", "n1"), ("ncl", "n1"))]
             + [[il(k), iv(k, f), "", ""] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("kd_sp", "p1"), ("sh_v", "n2"), ("cash_v", "n1"), ("debt_v", "n1"), ("lease_v", "n1"), ("ocr_v", "n1"), ("inv_k", "n2"))]
             + [[f"@DCF!A{DK['nc']}", f"@DCF!B{DK['nc']}|n1", "", ""], [f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n1", "", ""], [f"@DCF!A{DK['dd']}", f"@DCF!B{DK['dd']}|n1", "", ""]]},
    {"type": "table", "caption": "上檔三段歸因、市場隱含倍數與多角化比重", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("pd2", "n2"), ("mcap", "n0"), ("evnow", "n0"), ("impl", "n2"), ("evm", "n2"), ("rel", "n2"),
                                                             ("g1", "n2"), ("g2", "n2"), ("tvb", "p1"), ("ts1", "p1"), ("ts2", "p1"), ("ts3", "p1"), ("ts4", "p1"), ("ocrs", "n0"), ("wk", ""))]},
    {"type": "table", "collapse": True, "summary": "展開：同業 EV ÷ 營收與中位數", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}")] for k in ("evs_sym", "evs_auto", "evs_kgx", "evs_dfk", "evs_geek", "ev_med", "evm_log")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與目標價規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_dcf", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n2"), ("t_tgt", "n2"), ("dps_tgt", "n0"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到；EBITDA 率超過一的解只是數學解，不是可行值。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RV0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "fin", "asc", "adj", "oth", "pbt", "tax", "ni", "nim", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opm", "nim", "nig"}
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（百萬英鎊）× 情境 A／B／C 與營業利益率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 營業利益率（右軸，調整後口徑）。FY2026 含一次性關閉補償；三情境從 FY2027 開始分化。"},
    {"type": "note", "parts": ["會計口徑：IFRS（GAAP 口徑）；預測期為公司調整後口徑（不含調整項目，FY2026 調整項目另列在業外）。Ocado 管理口徑不列毛利：本表「毛利」列放調整後 EBITDA、「營業費用」列放折舊攤銷減損，營業成本＝營收減調整後 EBITDA。FY2023 只取得資料商口徑營收、EBITDA 與折舊，其餘為「未取得」。EPS 以便士計。"]},
    {"type": "table", "caption": "標準損益表（IFRS／GAAP 口徑，預測期為調整後；百萬英鎊，EPS 為便士）：FY2023–FY2025 實績、FY2026 指引與上半年實績、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + ("p1" if k in PCT else "n1") for c in STD] for k in STDROWS]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（百萬英鎊）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（調整後，百萬英鎊）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "EPS（便士）", "fmt": "n1", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "收支關卡現金流（自由現金流扣股利，百萬英鎊）", "fmt": "n0", "rows": {s: pl("gate", s, "F") for s in "ABC"}},
                 {"name": "參考：扣利息與租賃本金後（百萬英鎊，不進判定）", "fmt": "n0", "rows": {s: pl("gate2", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流（百萬英鎊）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['gate2']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n1"] * len(STD[3:])}}]}

SCN_FAM = [("mg_fy27", "p1"), ("mkt_y2028", "n2"), ("mkt_y2030", "n2"), ("mkt_y2032", "n2"), ("rel", "p1"), ("feeg", "p1"), ("tsm_fy27", "p1"), ("tsst", "p1"), ("logg", "p1")]
def rng_tab(cap, keys):
    return {"type": "table", "caption": cap, "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]}
drivers = {"id": "drivers", "title": "驅動因子：技術解決方案（模組數 × 每模組營收；線層級市場年增）與物流 → 分部營收 → 分部 EBITDA", "blocks": [
    {"type": "theme", "title": "營收依分部堆疊（百萬英鎊）與技術解決方案占比：FY2024–FY2032（情境 B）", "x": f"@PL!D{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "D"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "D"), "color": c} for k, c in (("ts_rec", "#b4472f"), ("ts_cls", "#e0a08f"), ("seg_log", "#0b7a80"))],
     "lines": [{"name": [f"@PL!A{B['tsshr']}"], "y": pl("tsshr", "B", "D"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝技術解決方案經常性營收（紅，命題模組）、一次性關閉補償（淺紅）與物流（青綠），合計等於合併營收；折線＝技術解決方案占合併營收（右軸）。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"] for f, fm in SCN_FAM]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "分部營收推導（情境 B；百萬英鎊）：模組數 × 每模組營收 → 技術解決方案 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[1:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['mod']}-{B['gr']}", "cols": ["A"] + STD[1:], "fmts": [""] + ["n2"] * len(STD[1:]),
                "row_fmt": {**{str(B[k]): {c: "p1" for c in STD[1:]} for k in ("modg", "mktg", "gr")}, **{str(B[k]): {c: "n1" for c in STD[1:]} for k in ("mod", "ts_rec", "ts_cls", "seg_ts", "seg_log", "rev")}}}},
    {"type": "table", "caption": "分部 EBITDA 與利益率（情境 B；百萬英鎊）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[1:]],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + ("p1" if k in ("tsm", "tsebshr") else "n1") for c in STD[1:]] for k in ("eb_ts", "eb_log", "tsm", "tsebshr", "gp", "op")]},
    {"type": "h3", "text": "一、技術解決方案（命題模組；實體 AI 分部）"},
    rng_tab("有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", (("g_anc", "p0"), ("mod_fy26", "n0"), ("mg_fy27_B", "p1"), ("rel_B", "p1"), ("feeg_B", "p1"), ("tsm_fy27_B", "p1"), ("tsst_B", "p1"), ("nc_ts", "p0"))),
    {"type": "h3", "text": "二、物流（服務 Ocado Retail）"},
    rng_tab("有敏感度區間的參數", (("logg_B", "p1"), ("logm", "p1"), ("evm_log", "n1"))),
    {"type": "h3", "text": "三、損益結構與全公司（折舊、資本支出、財務、折現）"},
    rng_tab("有敏感度區間的參數", (("da_fy26", "n0"), ("da_k", "n2"), ("cx_maint", "n0"), ("cx_mod", "n1"), ("adj_fy26", "n1"), ("rest_cash", "n0"), ("fin_fy26", "n1"), ("fin_lt", "n0"), ("asc_fy26", "n0"),
                         ("asc_lt", "n0"), ("tax_fy26", "n1"), ("tax_eff", "p0"), ("lease_pay", "n0"), ("fc_wc", "p0"), ("inv_k", "n2"), ("beta", "n3"), ("erp", "p1"), ("kd_sp", "p1"), ("g_cap", "p1"),
                         ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("w_dcf", "p0"), ("ev_med", "n2"))),
    {"type": "table", "collapse": True, "summary": "展開：FY2026 上半年實績與公司指引（固定輸入）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag"] for k in ("hy_rev", "hy_rev_ex", "hy_ts", "hy_log", "hy_ebitda", "hy_ebitda_ex", "hy_da", "hy_ebt", "hy_asc", "hy_adj", "hy_tax", "hy_ncf",
                                                                   "cls_rev", "cls_ebitda", "cls_cash", "gd_ts", "gd_tsm", "gd_logg", "gd_cx")]}]}

thesis["blocks"].insert(0, dict(pl_sec["blocks"][0]))
RE = wb["對帳"]
MD = find(RE, "多角化與合資說明", exact=False)
RE_END = MD - 2
HS, HE = find(H, "合併營收（FY2025 備考口徑）"), find(H, "平均在線模組數（個）")
recon = {"id": "recon", "title": "對帳：公司指引、共識、歷史與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{find(RC, '2026-05-31 淨負債', exact=False)}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1", ""],
                "row_fmt": {str(find(RC, "FY2026 技術解決方案 EBITDA 率")): {c: "p1" for c in "BCD"}}}},
    {"type": "table", "caption": "@Hist!A1", "head": [f"@Hist!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Hist", "rows": f"{HS}-{HE}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1", "tag"]}},
    {"type": "table", "caption": "多角化與合資說明：實體 AI 分部（技術解決方案）比重", "head": ["項目", "數值", "說明"],
     "rows": [[f"@對帳!A{MD + i}", f"@對帳!C{MD + i}" + ("|p1" if i <= 4 else ""), f"@對帳!I{MD + i}"] for i in (1, 2, 3, 4, 5)]},
    {"type": "note", "parts": [f"@對帳!A{MD + 6}"]},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（倉儲物流自動化）", "head": [f"@對帳!{c}2" for c in "ABCGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE_END}", "cols": ["A", "B", "C", "G", "I"], "fmts": ["", "", "", "tag", ""]}}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價、股數與共識的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n1"), ("rf", "p2"), ("sh_v", "n2"), ("cons_tp", "n1"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未取得」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：標為「未取得」的項目", "sheets": {"In": ["B"], "Hist": ["A"], "對帳": ["A", "C"]}, "empty": "沒有標為未取得的項目。"}]}

cfg = {"company": "Ocado Group", "ticker": "OCDO.L", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "技術解決方案能否在北美夥伴關站後恢復成長、並在成本節省後產生足以支撐現價的現金流；Ocado Retail 持股與物流對估值有多重要",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：新夥伴上線快、模組數與市場同速、成本節省全數落地）"}, {"key": "B", "name": "情境 B（基準）"},
                     {"key": "C", "name": "情境 C（保守：北美續關站、新夥伴延後、成本節省打折）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
