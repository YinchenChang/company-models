# 產生 physical_ai/uber/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/uber/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/uber/html.json
# 範本：physical_ai/denso/gen_html_json.py（整家公司模型）。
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

PREF = dict(s_hum="營收：Mobility 子列｜人類司機", s_av="營收：Mobility 子列｜經 Uber 平台", p_mob="營收：Mobility（叫車）", p_del="營收：Delivery（外送）", p_fr="營收：Freight（貨運）",
            rev="營收（合併）", chk1="檢查：分部合計", chk2="檢查：Mobility 子列", gr="營收年增率",
            o_mob="分部營業利益：Mobility", o_del="分部營業利益：Delivery", o_fr="分部營業利益：Freight", o_seg="分部營業利益合計", corp="公司 G&A、平台研發",
            op="營業利益", opm="營業利益率", cogs="營業成本", gp="毛利", gm="毛利率",
            opex="營業費用（", fin="業外：", pbt="稅前利益", tax="所得稅", cont="稅後淨利（含非控制）", nci="非控制權益損益", ni="稅後淨利（歸屬 Uber）",
            nim="淨利率", sh="股數（", eps="EPS（稀釋", nig="淨利年增率", da="折舊攤銷", sbca="股票報酬與其他調整項", ebitda="調整後 EBITDA（", cx="資本支出（", dwc="營運資金增加", fcff="FCFF（", div="股利", fcfad="自由現金流扣股利",
            mobb="參考：Mobility 未計自駕", avloss="參考：被 Robotaxi 分走", pen="參考：美國 Robotaxi 趟數滲透率", plat="參考：經 Uber／Lyft 平台", factor="參考：Mobility 自駕淨效果係數", avsh="參考：自駕平台營收占合併營收",
            mm_mob="參考：Mobility 分部營業利益率", mm_del="參考：Delivery 分部營業利益率", mm_fr="參考：Freight 分部營業利益率")
EXACT = {"rev", "gr", "cogs", "gp", "gm", "op", "opm", "pbt", "tax", "nci", "nim", "nig", "da", "dwc", "div", "o_seg"}
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = dict(hdr=h + 1, **{k: find(P, t, h, exact=(k in EXACT)) for k, t in PREF.items()})
B = PR["B"]
YC = "CDEFGHIJKL"   # PL：C＝FY2023 … L＝FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VR = {k: find(V, t, exact=False) for k, t in dict(
    dcfr="DCF 情境價值推到目標時點", cu="Comparable（未調整）", ca="Comparable（相對倍數調整後，進加權）", tps="各情境目標價", tp="加權目標價（美元）",
    dcf="DCF 目標價（情境加權）", cmp="Comparable 目標價（情境加權，進加權）", cons="市場共識目標價", px="現價（In 頁 px）", up="上檔空間", rt="估值評等（只看上檔空間）",
    gate="收支關卡：", rec="投資建議", dist="距最近級距邊界", bnd="翻轉目標價", a1="上檔三段歸因：DCF 貢獻", a2="上檔三段歸因：未調整 Comparable 貢獻",
    a3="上檔三段歸因：相對倍數調整貢獻", pd2="期間：持有", wk="WACC／ke／g／RONIC", pe="隱含前瞻 P/E", pe1="現價 ÷ 情境 B FY2027 EPS", pe2="Uber 現行 EV",
    pb="現價 ÷ 每股淨值", tvb="DCF 終值占 EV（情境 B）", ncps="淨現金與投資每股", invps="非流動投資 × 計入比例",
    ai1="自駕平台營收（經 Uber 平台的自駕趟次）占 FY2026", ai2="自駕平台營收占情境 B FY2027", ai3="自駕平台營收占情境 B FY2030", ai4="被 Robotaxi 分走的營收占",
    ai5="Mobility 自駕淨效果係數", ai6="自駕命題對加權目標價的淨影響",
    smob="Mobility（叫車）占情境 B", sdel="Delivery（外送）占情境 B", sfr="Freight（貨運）占情境 B").items()}
VR["gj"] = find(V, "入不敷出判定")
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")

DB = find(D, "情境 B（基準）")
DK = {k: find(D, t, exact=False) for k, t in dict(ke="ke（股權成本）", e="股權市值 E", dd="負債 D", kd="稅後 kd", wacc="WACC", g="永續成長率 g", ronic="RONIC", nc="淨現金與投資（2026-09-30）＝").items()}
DT = dict(pvx="明確期現值合計", tv="終值（FY2032 年底", pvtv="終值現值", ev="企業價值 EV", eq="股權價值", psv="每股價值（評價日）", d12="DCF 情境價值推到目標時點", tvsh="終值占 EV", alt="終值替代法",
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
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、終值替代法、組合案與對照案", rows=",".join(map(str, oth))))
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
        "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n2"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [f"@Val!A{VR['dcf']}", vv("dcf", "B", "n2"), ""],
                  [f"@Val!A{VR['cmp']}", vv("cmp", "B", "n2"), ""],
                  [il("px"), iv("px", "n2"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等 ", vv("rt"), "；收支關卡", vv("gj"), "。現金流折現腿以財報營業利益（已扣股票報酬）計、折現率 ", f"@DCF!B{DK['wacc']}|p1",
                 "；同業倍數腿用叫車（Lyft、Grab）與外送（DoorDash）同業，依 Uber 兩分部營業利益加權。距級距邊界 ", vv("dist", "B", "n1"), " 個百分點，目標價達 ", vv("bnd"), " 美元即升或降一級。自駕對目標價的淨影響 ", vv("ai6", "B", "sp1"), "，評等不由自駕決定。"]}

thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：Mobility 與 Delivery 的成長（情境 B 起始年增 ", iv("g_mob_B", "p0"), "、", iv("g_del_B", "p0"), "）、FY2030 Mobility 分部利益率（", iv("m_mob_B", "p0"), "）、公司調節占營收（", iv("corp_r", "p1"),
         "）、折現率（", f"@DCF!B{DK['wacc']}|p2", "）、同業倍數（", iv("evm_med", "n1"), " 倍）；自駕雙向效果不是承重項。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8", " ", "@README!A4"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n2"), " 美元（現金流折現 ", vv("dcf", "B", "n2"), "、同業倍數 ", vv("cmp", "B", "n2"), "），對現價 ", iv("px", "n2"), " 美元上檔 ", vv("up", "B", "sp1"),
         "，投資建議", vv("rec"), "；賣方平均目標價 ", iv("cons_tp", "n2"), " 美元（只作對照）。"],
        ["分歧來源：現金流折現以財報營業利益扣股票報酬、折現率 ", f"@DCF!B{DK['wacc']}|p1", "；同業倍數用三家業務加權 ", iv("evm_med", "n1"), " 倍，Uber 現行倍數是它的 ", vv("pe2", "B", "n2"), " 倍。"],
        ["盈利：FY2026 營業利益 ", f"@PL!F{B['op']}|n0", " 百萬美元（利益率 ", f"@PL!F{B['opm']}|p1", "），FY2025 實績 ", f"@PL!E{B['op']}|n0", "；情境 B FY2030 利益率 ", f"@PL!J{B['opm']}|p1", "。"],
        ["自駕雙向：情境 B FY2030 平台自駕營收占營收 ", vv("ai3", "B", "p1"), "，被分走的營收占叫車未計自駕營收 ", vv("ai4", "B", "p1"), "；對加權目標價淨影響 ", vv("ai6", "B", "sp1"), "。"],
        "@README!A6"]},
    {"type": "h3", "text": "範圍與實體 AI 比重說明"},
    {"type": "note", "parts": ["@README!A7"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "四個目標價與現價（美元；豎線＝現價）", "fmt": "n2",
     "items": [{"label": f"@Val!A{VR['dcf']}", "value": vv("dcf"), "series": 1}, {"label": f"@Val!A{VR['cmp']}", "value": vv("cmp"), "series": 2},
               {"label": f"@Val!A{VR['tp']}", "value": vv("tp"), "series": 0}, {"label": f"@Val!A{VR['cons']}", "value": vv("cons"), "series": 1}],
     "ref": {"label": il("px"), "value": iv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("dcf", "n2"), ("cmp", "n2"), ("tp", "n2"), ("cons", "n2"), ("px", "n2"), ("up", "sp1"), ("rt", ""), ("gj", ""), ("rec", ""), ("dist", "n1"), ("bnd", ""))]},
    {"type": "note", "parts": ["估值邊界：", "@README!A5", "。只看保守情境時情境目標價為 ", vv("tps", "D", "n2"), " 美元；同業倍數由美國叫車、美國外送與東南亞叫車三家依業務加權（分子為同一日收盤市值扣淨現金、分母為各公司第四季指引年化）；收購標的與業務不可比的同業排除，理由見同業表。"]},
    {"type": "table", "caption": "情境目標價（美元）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3", "@Val!E3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['dcfr']}-{VR['tps']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "n2", "n2", "n2"]}},
    {"type": "table", "caption": "@Val!A" + str(VR["gate"]), "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3"],
     "rows": [[f"@Val!A{VR['gate']}", vv("gate", "B", "n0"), vv("gate", "C", "n0"), vv("gate", "D", "n0")]]},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "DCF 彙總（百萬美元；每股為美元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("ev", "n0"), ("eq", "n0"), ("psv", "n2"), ("d12", "n2"), ("tvsh", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：DCF 其他項目、淨現金橋與折現率組成", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n0"), ("tv", "n0"), ("pvtv", "n0"), ("stub", "n0"), ("alt", "n2"))]
             + [[il(k), iv(k, f), "", ""] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("sh_v", "n1"), ("sh_dil", "n1"), ("cash_v", "n0"), ("sti_v", "n0"), ("debt_v", "n0"), ("lease_op", "n0"), ("lease_fin", "n0"),
                                                     ("inv_v", "n0"), ("inv_k", "n2"), ("eqi_v", "n0"), ("eqi_k", "n2"), ("dh_pct", "p1"), ("mi_v", "n0"), ("rnci_v", "n0"), ("vat_v", "n0"), ("dta_v", "n0"), ("dta_k", "n2"))]
             + [[f"@DCF!A{DK['nc']}", f"@DCF!B{DK['nc']}|n0", "", ""], [f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n0", "", ""], [f"@DCF!A{DK['dd']}", f"@DCF!B{DK['dd']}|n0", "", ""]]},
    {"type": "table", "caption": "上檔三段歸因、倍數與實體 AI 比重", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("pd2", "n2"), ("pe", "x1"), ("pe1", "x1"), ("pe2", "n2"), ("pb", "n2"), ("tvb", "p1"),
                                                             ("ncps", "n2"), ("invps", "n2"), ("ai1", "p2"), ("ai2", "p2"), ("ai3", "p2"), ("ai4", "p1"), ("ai5", "n3"), ("ai6", "sp1"),
                                                             ("smob", "p1"), ("sdel", "p1"), ("sfr", "p1"), ("wk", ""))]},
    {"type": "table", "collapse": True, "summary": "展開：同業 EV ÷ 調整後 EBITDA、納入與排除理由", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!I3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"I{inr(k)}")] for k in ("lyft_px", "lyft_sh", "lyft_nc", "lyft_eb", "evm_lyft", "dash_px", "dash_sh", "dash_nc", "dash_eb", "evm_dash", "grab_ish", "grab_nc", "grab_eb", "evm_grab", "evm_med", "evm_mix", "cmp_w28", "evm_self")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與目標價規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_dcf", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n2"), ("t_tgt", "n2"), ("dps_tgt", "n2"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。折現率調整一列的讀法：基準折現率加上反解值，就是現價隱含的折現率；利益率調整一列的讀法：各年營業利益率同時加減反解值。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RV0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opm", "nim", "nig"}
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（百萬美元）× 情境 A／B／C 與營業利益率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 營業利益率（右軸）。FY2023–FY2025 實績、FY2026 前三季實績加第四季指引推估，三情境從 FY2027 開始分化。"},
    {"type": "note", "parts": ["會計口徑：US GAAP（公司法定財報準則；市場常用的調整後 EBITDA 與 Non-GAAP EPS 不扣股票報酬，本表不用）。營業利益已扣股票報酬；業外含投資公允價值變動、利息與權益法損益。FY2024、FY2025 淨利含釋放評價備抵的所得稅利益，淨利年增率不具比較性。毛利與營業費用的拆分在 FY2026 起為假設值，不影響營業利益。"]},
    {"type": "table", "caption": "標準損益表（US GAAP；百萬美元，EPS 為美元）：FY2023–FY2025 實績、FY2026 前三季實績加第四季指引、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + ("p1" if k in PCT else "n2" if k == "eps" else "n1" if k == "sh" else "n0") for c in STD] for k in STDROWS]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（百萬美元）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（百萬美元）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "營業利益率", "fmt": "p1", "rows": {s: pl("opm", s, "F") for s in "ABC"}},
                 {"name": "EPS（美元）", "fmt": "n2", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣股利（百萬美元；收支關卡用）", "fmt": "n0", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流與調整後 EBITDA（百萬美元）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['fcfad']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n0"] * len(STD[3:])}}]}

SCN_FAM = ([(f"pen_fy{y}", "p1") for y in range(27, 33)] + [("plat_fy26", "p0"), ("plat_fy30", "p0"), ("k_av", "n2")] + [(k, "p1") for k in ("g_mob", "g_del", "g_fr", "m_mob", "m_del", "m_fr")])
def rng_tab(cap, keys):
    return {"type": "table", "caption": cap, "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]}
F6 = STD[3:]
drivers = {"id": "drivers", "title": "驅動因子：三個官方分部（叫車拆成人類司機與自駕平台）→ 合併營收 → 分部利益率", "blocks": [
    {"type": "theme", "title": "營收依分部與子列堆疊（百萬美元）與叫車自駕淨效果係數：FY2026–FY2032（情境 B）", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("s_av", "#b4472f"), ("s_hum", "#0b7a80"), ("p_del", "#6fc7cb"), ("p_fr", "#c9c9c9"))],
     "lines": [{"name": [f"@PL!A{B['factor']}"], "y": pl("factor", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝叫車（拆成人類司機與其他、經平台的自駕趟次；紅色＝實體 AI 子列）、外送、貨運，合計等於合併營收；折線＝叫車自駕淨效果係數（右軸；一表示沒有影響，低於一表示被自營業者分走的多於平台增量）。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"] for f, fm in SCN_FAM]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "分部營收推導（情境 B；百萬美元）：分部與子列 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in F6],
     "rowgen": {"sheet": "PL", "rows": f"{B['s_hum']}-{B['gr']}", "cols": ["A"] + F6, "fmts": [""] + ["n0"] * len(F6), "row_fmt": {str(B["gr"]): {c: "p1" for c in F6}}}},
    {"type": "table", "caption": "自駕雙向效果（命題模組；情境 B）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in F6],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|{fm}" for c in F6] for k, fm in (("mobb", "n0"), ("pen", "p1"), ("plat", "p0"), ("avloss", "n0"), ("s_av", "n0"), ("factor", "n3"), ("avsh", "p2"))]},
    {"type": "table", "caption": "分部營業利益（情境 B；百萬美元）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in F6],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|{fm}" for c in F6] for k, fm in (("o_mob", "n0"), ("o_del", "n0"), ("o_fr", "n0"), ("o_seg", "n0"), ("corp", "n0"), ("op", "n0"),
                                                                                  ("mm_mob", "p1"), ("mm_del", "p1"), ("mm_fr", "p1"), ("opm", "p1"))]},
    {"type": "h3", "text": "一、叫車與自駕（命題模組；線層級美國滲透率與經平台占比）"},
    rng_tab("有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", (("us_sh", "p0"), ("intl_k", "n2"), ("k_av_B", "n2"), ("avx", "n2"), ("g_mob_B", "p1"), ("m_mob_B", "p1"))),
    {"type": "h3", "text": "二、外送與貨運"},
    rng_tab("有敏感度區間的參數", (("g_del_B", "p1"), ("g_fr_B", "p1"), ("gfade", "n2"), ("m_del_B", "p1"), ("m_fr_B", "p1"))),
    {"type": "h3", "text": "三、全公司（第四季錨點、調節、現金流、折現）"},
    rng_tab("有敏感度區間的參數", (("gbk_q4g", "n0"), ("ebit_q4g", "n0"), ("brg_q4", "n0"), ("g_anc", "p0"), ("nonop_q4", "n0"), ("corp_r", "p1"), ("madj", "p1"), ("cogs_r", "p1"),
                         ("nonop", "n0"), ("tax_w", "p0"), ("nci_fc", "n0"), ("fc_da", "p1"), ("fc_cx", "p1"), ("av_cx", "n0"), ("fc_wc", "p0"), ("adj_r", "p1"), ("stub_w", "n2"),
                         ("sh_sel", "n0"), ("inv_k", "n2"), ("eqi_k", "n2"), ("dh_shk", "n0"), ("beta", "n3"), ("erp", "p1"), ("g_cap", "p1"), ("ronic_sp", "p1"),
                         ("wacc_adj", "p1"), ("wacc_ovr", "p1"), ("w_dcf", "p0"), ("evm_med", "n2"))),
    {"type": "table", "collapse": True, "summary": "展開：前三季實績與第三季（固定輸入）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n0"), f"@In!G{inr(k)}|tag"] for k in ("rev9_mob", "rev9_del", "rev9_fr", "sop9_mob", "sop9_del", "sop9_fr", "op_9m", "ni_9m", "gbk_q3")]}]}

thesis["blocks"].insert(0, dict(pl_sec["blocks"][0]))
RE = wb["對帳"]
QS = find(Q, "分部營收：Mobility（叫車）"); QE = find(Q, "檢查：分部合計 − 合併營收（應為 0）")
MD = find(RE, "整家公司模型與實體 AI 比重說明", exact=False)
RE_END = MD - 2
QH = find(Q, "分部營業利益（2026 起的新分部衡量）")
QG = find(Q, "地區別營收：美國與加拿大")
recon = {"id": "recon", "title": "對帳：公司指引、共識、分部與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{find(RC, '加權目標價 vs 賣方平均目標價')}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n0", "n0", "n0", ""],
                "row_fmt": {str(find(RC, "加權目標價 vs 賣方平均目標價")): {c: "n2" for c in "BCD"}, str(find(RC, "FY2027 EPS", exact=False)): {c: "n2" for c in "BCD"}}}},
    {"type": "table", "caption": "官方分部營收實績（百萬美元）", "head": [f"@Q!{c}2" for c in "ABCDEF"],
     "rowgen": {"sheet": "Q", "rows": f"{QS}-{QE}", "cols": ["A", "B", "C", "D", "E", "F"], "fmts": ["", "n0", "n0", "n0", "n0", "n0"]}},
    {"type": "table", "caption": "分部營業利益實績（百萬美元）", "head": [f"@Q!{c}{QH}" for c in "AEF"],
     "rowgen": {"sheet": "Q", "rows": f"{QH + 1}-{QH + 4}", "cols": ["A", "E", "F"], "fmts": ["", "n0", "n0"]}},
    {"type": "table", "caption": "地區別營收實績（百萬美元）", "head": [f"@Q!{c}{QG - 1}" for c in "ABCDE"],
     "rowgen": {"sheet": "Q", "rows": f"{QG}-{QG + 3}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n0", "n0", "n0", "n0"]}},
    {"type": "note", "parts": [f"@Q!A{find(Q, '註：', exact=False)}"]},
    {"type": "table", "caption": "實體 AI 比重說明", "head": ["項目", "數值", "說明"],
     "rows": [[f"@對帳!A{MD + i}", f"@對帳!C{MD + i}" + ("|p2" if i <= 3 else "|sp1" if i == 4 else ""), f"@對帳!I{MD + i}"] for i in (1, 2, 3, 4, 5)]},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（Robotaxi）", "head": [f"@對帳!{c}2" for c in "ABCGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE_END}", "cols": ["A", "B", "C", "G", "I"], "fmts": ["", "", "", "tag", ""]}}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價與倍數的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n2"), ("lyft_px", "n2"), ("rf", "p2"), ("evm_self", "n2"), ("cons_tp", "n2"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未找到」清單"},
    {"type": "scan", "needle": "未找到", "collapse": True, "summary": "展開：標為「未找到」的項目", "sheets": {"In": ["B", "I"], "Hist": ["A"], "Q": ["A"], "對帳": ["A", "C"]}, "empty": "沒有標為未找到的項目。"}]}

cfg = {"company": "Uber", "ticker": "UBER", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "叫車與外送兩個成熟分部的成長與利益率能否支持現價；自駕對 Uber 是平台增量還是被自營業者分走訂單，淨效果有多大",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：分部成長與利益率較高、自駕滲透低且多經平台、分潤較高）"}, {"key": "B", "name": "情境 B（基準）"},
                     {"key": "C", "name": "情境 C（保守：成長放緩、自駕滲透高且多由業者自營、分潤低）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
