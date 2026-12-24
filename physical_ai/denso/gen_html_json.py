# 產生 physical_ai/denso/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/denso/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/denso/html.json
# 範本：physical_ai/khi/gen_html_json.py（日本 3 月決算、多角化）。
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

PREF = dict(p_th="營收：サーマルシステム", p_pt="營收：パワトレインシステム", s_adas="營收：ADAS", s_meo="營收：その他モビリティエレクトロニクス",
            p_me="營收：モビリティエレクトロニクス", p_el="營收：エレクトリフィケーションシステム", p_ad="營收：先進デバイス", p_oa="營收：その他（自動車分野）",
            s_fa="營收：FA", s_nao="營收：その他非車載", p_na="營收：非車載事業分野",
            rev="營收（合併）", chk1="檢查：製品別合計", chk2="檢查：モビリティエレクトロニクス子列", chk3="檢查：非車載子列", gr="營收年增率", cogs="營業成本", gp="毛利", gm="毛利率",
            opex="營業費用（", op="營業利益", opm="營業利益率", fin="業外：", pbt="稅前利益", tax="所得稅", cont="稅後淨利（含非支配）", nci="非支配股東損益", ni="稅後淨利（歸屬母公司）",
            nim="淨利率", sh="股數（", eps="EPS（基本", nig="淨利年增率", da="折舊攤銷", cx="資本支出", dwc="營運資金增加", fcff="FCFF（", div="股利", fcfad="自由現金流扣股利",
            lineg="參考：ADAS 年增驅動", adassh="參考：ADAS 占合併營收", paish="參考：實體 AI 相關")
EXACT = {"rev", "gr", "cogs", "gp", "gm", "op", "opm", "pbt", "tax", "nci", "nim", "nig", "da", "cx", "dwc", "div"}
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
    gate="收支關卡：", rec="投資建議", dist="距最近級距邊界", bnd="翻轉目標價", a1="上檔三段歸因：DCF 貢獻", a2="上檔三段歸因：未調整 Comparable 貢獻",
    a3="上檔三段歸因：相對倍數調整貢獻", pd2="期間：持有", wk="WACC／ke／g／RONIC", pe="隱含前瞻 P/E", pe1="現價 ÷ 情境 B FY2027 EPS", pe2="現行前瞻 P/E（現價",
    pb="現價 ÷ 每股淨資產", tvb="DCF 終值占 EV（情境 B）", ncps="淨現金與投資每股", invps="其他金融資產（以股權為主）",
    ai1="實體 AI 相關（ADAS＋FA）占 FY2025", ai2="實體 AI 相關（ADAS＋FA）占情境 B", ai3="實體 AI 相關占估值比重",
    sme="モビリティエレクトロニクス", sth="サーマルシステム", spt="パワトレインシステム", sel="エレクトリフィケーションシステム",
    g1="同業子群中位數（純展示）：傳統", g2="同業子群中位數（純展示）：中國").items()}
VR["gj"] = find(V, "入不敷出判定")
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")

DB = find(D, "情境 B（基準）")
DK = {k: find(D, t, exact=False) for k, t in dict(ke="ke（股權成本）", e="股權市值 E", dd="負債 D", kd="稅後 kd", wacc="WACC", g="永續成長率 g", ronic="RONIC", nc="淨現金與投資（2026-09-30）＝").items()}
DT = dict(pvx="明確期現值合計", tv="終值（FY2032 年底", pvtv="終值現值", ev="企業價值 EV", eq="股權價值", psv="每股價值（評價日）", d12="DCF 情境價值推到目標時點", tvsh="終值占 EV", alt="終值替代法", mnow="對照：現價隱含的 EV", mtv="對照：模型終值 ÷", altm="對照：終值改用現價隱含倍數",
          stub="＋Stub 期 FCFF")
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
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、β 來源、組合案與終值做法", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in small(rs) if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True,
                                summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（加權目標價、DCF 目標價、估值評等與收支關卡）",
                    "head": [f"@Sens!{c}{SH}" for c in "ABDEFGHI"],
                    "rowgen": {"sheet": "Sens", "rows": f"{SH + 1}-{s_end}", "cols": ["A", "B", "D", "E", "F", "G", "H", "I"], "fmts": ["", "", "n0", "sp1", "n0", "sp1", "", "n1"]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n0"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [f"@Val!A{VR['dcf']}", vv("dcf", "B", "n0"), ""],
                  [f"@Val!A{VR['cmp']}", vv("cmp", "B", "n0"), ""],
                  [il("px"), iv("px", "n0"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等 ", vv("rt"), "；收支關卡", vv("gj"), "。現金流折現腿含持有股權（每股 ", vv("invps", "B", "n0"), " 日圓）且折現率 ", f"@DCF!B{DK['wacc']}|p1",
                 "；同業倍數腿只有 ", vv("cmp", "B", "n0"), " 日圓。距級距邊界 ", vv("dist", "B", "n1"), " 個百分點，目標價達 ", vv("bnd"), " 日圓即升或降一級。ADAS 與工廠自動化只占營收 ", vv("ai1", "B", "p0"), "，評等不由實體 AI 決定。"]}

thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：FY2030 營業利益率（情境 B ", iv("opmt_B", "p1"), "）、持有股權計入比例（", iv("inv_k", "p0"), "）、折現率（", f"@DCF!B{DK['wacc']}|p2", "）、同業前瞻本益比中位數（",
         iv("pe_med", "n1"), " 倍）；ADAS 營收水準不是承重項。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8", " ", "@README!A4"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n0"), " 日圓（現金流折現 ", vv("dcf", "B", "n0"), "、同業倍數 ", vv("cmp", "B", "n0"), "），對現價 ", iv("px", "n0"), " 日圓上檔 ", vv("up", "B", "sp1"),
         "，投資建議", vv("rec"), "；資料商彙整的賣方平均目標價 ", iv("cons_tp", "n0"), " 日圓（決算前，只作對照）。"],
        ["兩法分歧：現金流折現腿含持有股權每股 ", vv("invps", "B", "n0"), " 日圓、終值占企業價值 ", vv("tvb", "B", "p0"), "；同業倍數腿用九家（韓、港、德、中、美、日）同業中位數 ", iv("pe_med", "n1"),
         " 倍，電裝現行前瞻本益比是其 ", vv("pe2", "B", "n2"), " 倍。"],
        ["盈利：FY2026 公司見通し營業利益 ", f"@PL!F{B['op']}|n1", " 十億日圓（利益率 ", f"@PL!F{B['opm']}|p1", "），FY2025 實績 ", f"@PL!E{B['op']}|n1",
         "；情境 B FY2030 利益率 ", f"@PL!J{B['opm']}|p1", "，低於公司中期目標。"],
        ["實體 AI：ADAS 與工廠自動化占 FY2025 營收 ", vv("ai1", "B", "p1"), "、占估值約 ", vv("ai3", "B", "p1"), "（推估）；情境 B 次年度營收中車用電子占 ", vv("sme", "B", "p0"),
         "、熱管理占 ", vv("sth", "B", "p0"), "。"],
        "@README!A6"]},
    {"type": "h3", "text": "範圍與實體 AI 比重說明"},
    {"type": "note", "parts": ["@README!A7"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "四個目標價與現價（日圓；豎線＝現價）", "fmt": "n0",
     "items": [{"label": f"@Val!A{VR['dcf']}", "value": vv("dcf"), "series": 1}, {"label": f"@Val!A{VR['cmp']}", "value": vv("cmp"), "series": 2},
               {"label": f"@Val!A{VR['tp']}", "value": vv("tp"), "series": 0}, {"label": f"@Val!A{VR['cons']}", "value": vv("cons"), "series": 1}],
     "ref": {"label": il("px"), "value": iv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("dcf", "n0"), ("cmp", "n0"), ("tp", "n0"), ("cons", "n0"), ("px", "n0"), ("up", "sp1"), ("rt", ""), ("gj", ""), ("rec", ""), ("dist", "n1"), ("bnd", ""))]},
    {"type": "note", "parts": ["估值邊界：", "@README!A5", "。只看保守情境時情境目標價為 ", vv("tps", "D", "n0"), " 日圓；同業倍數的分子為同一日收盤、分母為各同業在本專案模型的次年度每股盈餘（同口徑，不是賣方共識），乘上電裝目標時點之後一年的每股盈餘。"]},
    {"type": "table", "caption": "情境目標價（日圓）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3", "@Val!E3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['dcfr']}-{VR['tps']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n0", "n0", "n0", "n0"]}},
    {"type": "table", "caption": "@Val!A" + str(VR["gate"]), "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3"],
     "rows": [[f"@Val!A{VR['gate']}", vv("gate", "B", "n1"), vv("gate", "C", "n1"), vv("gate", "D", "n1")]]},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "DCF 彙總（十億日圓；每股為日圓）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("ev", "n1"), ("eq", "n1"), ("psv", "n0"), ("d12", "n0"), ("tvsh", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：DCF 其他項目與折現率組成", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n1"), ("tv", "n1"), ("pvtv", "n1"), ("stub", "n1"), ("alt", "n0"), ("mnow", "n1"), ("mtv", "n1"), ("altm", "n0"))]
             + [[il(k), iv(k, f), "", ""] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("sh_v", "n3"), ("cash_v", "n1"), ("debt_v", "n1"), ("lease_v", "n1"),
                                                     ("inv_v", "n1"), ("inv_k", "n2"), ("eqi_v", "n1"), ("pens_v", "n1"), ("pens_k", "n2"), ("mi_v", "n1"))]
             + [[f"@DCF!A{DK['nc']}", f"@DCF!B{DK['nc']}|n1", "", ""], [f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n1", "", ""], [f"@DCF!A{DK['dd']}", f"@DCF!B{DK['dd']}|n1", "", ""]]},
    {"type": "table", "caption": "上檔三段歸因、倍數與實體 AI 比重", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("pd2", "n2"), ("pe", "x1"), ("pe1", "x1"), ("pe2", "n2"), ("pb", "n2"), ("tvb", "p1"),
                                                             ("ncps", "n0"), ("invps", "n0"), ("ai1", "p1"), ("ai2", "p1"), ("ai3", "p1"), ("sme", "p1"), ("sth", "p1"), ("spt", "p1"), ("sel", "p1"), ("wk", ""))]},
    {"type": "table", "collapse": True, "summary": "展開：同業前瞻 P/E、中位數與子群", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}")] for k in ("pe_mobis", "pe_nexteer", "pe_schaeffler", "pe_bethel", "pe_tuopu", "pe_mando", "pe_bwa", "pe_aptv", "pe_jtk", "pe_mbly", "pe_med", "pe_self")]
             + [[f"@Val!A{VR[k]}", vv(k, "B", "n2"), "", f"@Val!F{VR[k]}"] for k in ("g1", "g2")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與目標價規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_dcf", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n2"), ("t_tgt", "n2"), ("dps_tgt", "n0"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。折現率調整一列的讀法：基準折現率加上反解值，就是現價隱含的折現率；利益率調整一列的讀法：各年營業利益率同時加減反解值。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RV0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opm", "nim", "nig"}
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（十億日圓）× 情境 A／B／C 與營業利益率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 營業利益率（右軸）。FY2023–FY2025 實績、FY2026 公司見通し三情境相同（三月期），分化從 FY2027 開始。"},
    {"type": "note", "parts": ["會計口徑：IFRS（公司法定財報準則），未做 Non-GAAP 調整；三月期，FY2026 為二〇二七年三月期（公司稱二〇二六年度）。營業利益為公司財報口徑（不含金融收益與持分法投資損益，兩者列在業外）；毛利與營業費用的拆分在 FY2026 起為假設值，不影響營業利益。"]},
    {"type": "table", "caption": "標準損益表（IFRS；十億日圓，EPS 為日圓）：FY2023–FY2025 實績、FY2026 公司見通し、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + ("p1" if k in PCT else "n1" if k == "eps" else "n2" if k == "sh" else "n1") for c in STD] for k in STDROWS]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（十億日圓）", "fmt": "n1", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（十億日圓）", "fmt": "n1", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "營業利益率", "fmt": "p1", "rows": {s: pl("opm", s, "F") for s in "ABC"}},
                 {"name": "EPS（日圓）", "fmt": "n1", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣股利（十億日圓；收支關卡用）", "fmt": "n1", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流與股東回饋（十億日圓）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['fcfad']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n1"] * len(STD[3:])}}]}

SCN_FAM = ([(f"mkt_fy{y}", "n2") for y in ("26", "30", "32")] + [("adk", "n2")] + [(k, "p1") for k in ("gfa", "gth", "gpt", "gme", "gel", "gad", "goa", "gna", "opmt")])
def rng_tab(cap, keys):
    return {"type": "table", "caption": cap, "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]}
drivers = {"id": "drivers", "title": "驅動因子：七個製品別（ADAS、FA 為命題子列）→ 合併營收 → 全公司利益率", "blocks": [
    {"type": "theme", "title": "營收依製品別與子列堆疊（十億日圓）與 ADAS＋FA 占比：FY2026–FY2032（情境 B）", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("s_adas", "#b4472f"), ("s_fa", "#e08a5c"), ("s_meo", "#0b7a80"), ("p_th", "#3fa3a8"), ("p_pt", "#6fc7cb"),
                                                                                         ("p_el", "#a8dcde"), ("p_ad", "#c9c9c9"), ("p_oa", "#8a8c8c"), ("s_nao", "#5a5c5c"))],
     "lines": [{"name": [f"@PL!A{B['paish']}"], "y": pl("paish", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝七個製品別（車用電子拆成 ADAS 與其他、非車載拆成 FA 與其他；紅色系＝實體 AI 相關子列），合計等於合併營收；折線＝ADAS＋FA 占合併營收（右軸）。FY2026 為公司見通し同比例放大。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"] for f, fm in SCN_FAM]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "製品別營收推導（情境 B；十億日圓）：製品別與子列 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['p_th']}-{B['gr']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n1"] * len(STD[3:]), "row_fmt": {str(B["gr"]): {c: "p1" for c in STD[3:]}}}},
    {"type": "table", "caption": "ADAS 命題模組（情境 B）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[4:]],
     "rows": [[f"@PL!A{B['lineg']}"] + [f"@PL!{c}{B['lineg']}" + ("|p1" if c >= "G" else "") for c in STD[4:]], [f"@PL!A{B['s_adas']}"] + [f"@PL!{c}{B['s_adas']}|n1" for c in STD[4:]],
              [f"@PL!A{B['adassh']}"] + [f"@PL!{c}{B['adassh']}|p1" for c in STD[4:]], [f"@PL!A{B['paish']}"] + [f"@PL!{c}{B['paish']}|p1" for c in STD[4:]],
              [f"@PL!A{B['op']}"] + [f"@PL!{c}{B['op']}|n1" for c in STD[4:]], [f"@PL!A{B['opm']}"] + [f"@PL!{c}{B['opm']}|p1" for c in STD[4:]]]},
    {"type": "h3", "text": "一、ADAS 與 FA（命題模組；線層級中國智能內容市場年增 × 傳導係數；FA 為公司說明值起點）"},
    rng_tab("有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", (("adas_fy25", "n1"), ("adas_g26", "p1"), ("adk_B", "n2"), ("adasx", "n2"), ("fa_fy25", "n1"), ("fa_g26", "p1"), ("gfa_B", "p1"))),
    {"type": "h3", "text": "二、熱管理、動力系統與車用電子"},
    rng_tab("有敏感度區間的參數", (("gth_B", "p1"), ("gpt_B", "p1"), ("gme_B", "p1"))),
    {"type": "h3", "text": "三、電動化、先進元件、其他汽車與非車載"},
    rng_tab("有敏感度區間的參數", (("gel_B", "p1"), ("gad_B", "p1"), ("goa_B", "p1"), ("gna_B", "p1"), ("toyo_shk", "p1"))),
    {"type": "h3", "text": "四、全公司（利益率、現金流、折現）"},
    rng_tab("有敏感度區間的參數", (("g_anc", "p0"), ("opmt_B", "p1"), ("madj", "p1"), ("opex_r", "p1"), ("nonop26", "n1"), ("nonop", "n1"), ("nci_fc", "n1"), ("tax_w", "p0"),
                         ("fc_da", "p1"), ("fc_cx", "p1"), ("fc_wc", "p0"), ("pay_r", "p0"), ("stub_w", "n2"), ("inv_k", "n2"), ("pens_k", "n2"),
                         ("beta", "n3"), ("erp", "p1"), ("g_cap", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("wacc_ovr", "p1"), ("w_dcf", "p0"), ("pe_med", "n2"))),
    {"type": "table", "collapse": True, "summary": "展開：FY2026 公司見通し（固定輸入）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag"] for k in ("guid_rev", "guid_op", "guid_ni", "guid_eps", "divd_fy26")]}]}

thesis["blocks"].insert(0, dict(pl_sec["blocks"][0]))
RE = wb["對帳"]
QS = find(Q, "日本 外部顧客營收"); QE = find(Q, "實體 AI 相關（ADAS＋FA）占合併營收")
MD = find(RE, "多角化與實體 AI 比重說明", exact=False)
RE_END = MD - 2
QH = find(Q, "上期（4–9 月）")
recon = {"id": "recon", "title": "對帳：公司見通し、中期目標、共識、分部與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{find(RC, '加權目標價 vs 賣方平均目標價')}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1", ""],
                "row_fmt": {str(find(RC, "加權目標價 vs 賣方平均目標價")): {c: "n0" for c in "BCD"},
                            str(find(RC, "FY2030 營業利益率", exact=False)): {c: "p1" for c in "BCD"}}}},
    {"type": "table", "caption": "官方地區分部、製品別與子列：實績（十億日圓）", "head": [f"@Q!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Q", "rows": f"{QS}-{QE}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1", "tag"],
                "row_fmt": {str(QE): {c: "p1" for c in "BCD"}}}},
    {"type": "table", "caption": "上期實績（十億日圓）", "head": [f"@Q!{c}{QH}" for c in "ABCD"],
     "rowgen": {"sheet": "Q", "rows": f"{QH + 1}-{QH + 9}", "cols": ["A", "B", "C", "D"], "fmts": ["", "n1", "n1", "sp1"]}},
    {"type": "note", "parts": [f"@Q!A{find(Q, '註：', exact=False)}"]},
    {"type": "table", "caption": "實體 AI 比重說明", "head": ["項目", "數值", "說明"],
     "rows": [[f"@對帳!A{MD + i}", f"@對帳!C{MD + i}" + ("|p1" if i <= 3 else ""), f"@對帳!I{MD + i}"] for i in (1, 2, 3, 4)]},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（智慧車）", "head": [f"@對帳!{c}2" for c in "ABCGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE_END}", "cols": ["A", "B", "C", "G", "I"], "fmts": ["", "", "", "tag", ""]}}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價與倍數的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n0"), ("rf", "p2"), ("pe_self", "n2"), ("cons_tp", "n0"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未找到」清單"},
    {"type": "scan", "needle": "未找到", "collapse": True, "summary": "展開：標為「未找到」的項目", "sheets": {"In": ["B", "I"], "Hist": ["A"], "Q": ["A"], "對帳": ["A", "C"]}, "empty": "沒有標為未找到的項目。"}]}

cfg = {"company": "電裝 Denso", "ticker": "6902.T", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "全公司營業利益率回升與持有股權價值能否支持高於現價的目標價；ADAS（實體 AI 的切入點）對結論有多重要",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：利益率接近公司中期目標、電動化與 ADAS 成長較快）"}, {"key": "B", "name": "情境 B（基準）"},
                     {"key": "C", "name": "情境 C（保守：材料與人工成本侵蝕利益率、ADAS 份額流失、內燃機零件加速縮小）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
