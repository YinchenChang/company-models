# 產生 physical_ai/khi/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/khi/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/khi/html.json
# 範本：physical_ai/nachi/gen_html_json.py（日本多角化）。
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

PREF = dict(seg_ae="營收：航空宇宙システム", seg_rs="營收：車両", seg_es="營收：エネルギーソリューション＆マリン", s_hydr="營收：油圧機器", s_robo="營收：ロボット",
            seg_pm="營收：精密機械・ロボット", seg_ps="營收：パワースポーツ＆エンジン", seg_ot="營收：その他",
            rev="營收（合併）", chk1="檢查：分部合計 − 合併營收", chk2="檢查：子列合計", gr="營收年增率", cogs="營業成本", gp="毛利", gm="毛利率", sga="銷售及管理費用",
            eqo="持分法投資損益＋其他收支淨額", opex="營業費用（", op="營業利益", opm="營業利益率",
            op_ae="分部事業利益：航空宇宙システム", op_rs="分部事業利益：車両", op_es="分部事業利益：エネルギーソリューション＆マリン", op_pm="分部事業利益：精密機械・ロボット",
            op_ps="分部事業利益：パワースポーツ＆エンジン", op_ot="分部事業利益：その他", op_adj="分部事業利益調整額",
            fin="業外：", pbt="稅前利益", tax="所得稅", cont="稅後淨利（含非支配）", nci="非支配股東損益", ni="稅後淨利（歸屬母公司）", nim="淨利率",
            sh="股數（", eps="EPS（基本", nig="淨利年增率", da="折舊攤銷", cx="資本支出", dwc="營運資金增加", fcff="FCFF（", div="股利", fcfad="自由現金流扣股利",
            instg="參考：全球工業機器人裝機年增", semi="參考：機器人分野別—半導體向け", robsh="參考：機器人占合併營收", robop="參考：機器人占合併營業利益")
EXACT = {"rev", "gr", "cogs", "gp", "gm", "sga", "eqo", "op", "opm", "pbt", "tax", "nci", "nim", "nig", "da", "cx", "dwc", "div"}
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
    pb="現價 ÷ 每股淨資產", tvb="DCF 終值占 EV（情境 B）", rob1="實體 AI 分部（機器人）占 FY2026 合併營收", rob2="實體 AI 分部（機器人）占估值比重",
    sae="航空宇宙システム（航太系統）占情境 B", ses="エネルギーソリューション＆マリン（能源與船舶）占情境 B", spm="精密機械・ロボット（精密機械與機器人）占情境 B",
    sps="パワースポーツ＆エンジン（動力運動與引擎）占情境 B", g1="同業子群中位數（純展示）：機器人與自動化", g2="同業子群中位數（純展示）：軸承").items()}
VR["gj"] = find(V, "入不敷出判定")
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")

DB = find(D, "情境 B（基準）")
DK = {k: find(D, t, exact=False) for k, t in dict(ke="ke（股權成本）", e="股權市值 E", dd="負債 D", kd="稅後 kd", wacc="WACC", g="永續成長率 g", ronic="RONIC", nc="淨現金與投資（2026-09-30）＝").items()}
DT = dict(pvx="明確期現值合計", tv="終值（FY2032 年底", pvtv="終值現值", ev="企業價值 EV", eq="股權價值", psv="每股價值（評價日）", d12="DCF 情境價值推到目標時點", tvsh="終值占 EV", alt="終值替代法",
          stub="＋Stub 期自由現金流")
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
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（加權目標價、DCF 目標價、估值評等與收支關卡）",
                    "head": [f"@Sens!{c}{SH}" for c in "ABDEFGHI"],
                    "rowgen": {"sheet": "Sens", "rows": f"{SH + 1}-{s_end}", "cols": ["A", "B", "D", "E", "F", "G", "H", "I"], "fmts": ["", "", "n0", "sp1", "n0", "sp1", "", "n1"]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n0"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [f"@Val!A{VR['dcf']}", vv("dcf", "B", "n0"), ""],
                  [f"@Val!A{VR['cmp']}", vv("cmp", "B", "n0"), ""],
                  [il("px"), iv("px", "n0"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等 ", vv("rt"), "；收支關卡", vv("gj"), "。上檔來自航太與能源船舶利益率回升：折現率 ", f"@DCF!B{DK['wacc']}|p1", "，終值占企業價值 ", vv("tvb", "B", "p0"),
                 "；只看保守情境時為 ", vv("tps", "D", "n0"), " 日圓。機器人只占營收 ", vv("rob1", "B", "p0"), "，評等不由機器人決定。"]}

thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：航太與能源船舶的 FY2032 事業利益率（情境 B ", iv("mtgt_ae_B", "p1"), "、", iv("mtgt_es_B", "p1"), "）、折現率（", f"@DCF!B{DK['wacc']}|p2", "）、分部利益加權的同業前瞻本益比（",
         iv("pe_mix", "n1"), " 倍）、資本支出占營收（", iv("fc_cx", "p1"), "）；機器人營收水準不是承重項。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8", " ", "@README!A4"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n0"), " 日圓（DCF ", vv("dcf", "B", "n0"), "、Comparable ", vv("cmp", "B", "n0"), "），對現價 ", iv("px", "n0"), " 日圓上檔 ", vv("up", "B", "sp1"),
         "，投資建議", vv("rec"), "；資料商彙整的賣方平均目標價 ", iv("cons_tp", "n0"), " 日圓（決算前，只作對照）。"],
        ["多角化：機器人占 FY2026 公司計畫營收 ", vv("rob1", "B", "p1"), "、占估值約 ", vv("rob2", "B", "p1"), "（推估）；情境 B 次年度分部事業利益中，航太占 ", vv("sae", "B", "p0"),
         "、能源與船舶占 ", vv("ses", "B", "p0"), "、動力運動占 ", vv("sps", "B", "p0"), "。"],
        ["盈利回升：FY2026 公司計畫營收 ", f"@PL!F{B['rev']}|n1", " 十億日圓、事業利益 ", f"@PL!F{B['op']}|n1", "（利益率 ", f"@PL!F{B['opm']}|p1",
         "），FY2025 實績事業利益 ", f"@PL!E{B['op']}|n1", "；情境 B FY2030 利益率 ", f"@PL!J{B['opm']}|p1", "，低於公司目標。"],
        ["現金流偏弱：情境 B 收支關卡（FY2026–FY2030 自由現金流扣股利合計）", vv("gate", "C", "n1"), " 十億日圓，樂觀情境因增產占用營運資金與資本支出反而為 ", vv("gate", "B", "n1"),
         "；折現率 ", f"@DCF!B{DK['wacc']}|p2", " 與永續成長率 ", f"@DCF!B{DK['g']}|p2", " 接近，終值占比高。"],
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
    {"type": "note", "parts": ["估值邊界：", "@README!A5", "。只看保守情境時情境目標價為 ", vv("tps", "D", "n0"), " 日圓；同業倍數由重工同業與機械、機器人同業依分部利益比重合併，乘目標時點起算十二個月的每股盈餘；重工同業倍數為十二月中旬最近取得的收盤除以十月資料商頁面隱含的前瞻每股盈餘，與現價日不同日。"]},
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
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n1"), ("tv", "n1"), ("pvtv", "n1"), ("stub", "n1"), ("alt", "n0"))]
             + [[il(k), iv(k, f), "", ""] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("sh_v", "n3"), ("cash_v", "n1"), ("debt_v", "n1"), ("lease_v", "n1"),
                                                     ("dlike_v", "n1"), ("dlike_k", "n2"), ("inv_v", "n1"), ("inv_k", "n2"), ("mi_v", "n1"))]
             + [[f"@DCF!A{DK['nc']}", f"@DCF!B{DK['nc']}|n1", "", ""], [f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n1", "", ""], [f"@DCF!A{DK['dd']}", f"@DCF!B{DK['dd']}|n1", "", ""]]},
    {"type": "table", "caption": "上檔三段歸因、倍數與多角化比重", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("pd2", "n2"), ("pe", "x1"), ("pe1", "x1"), ("pe2", "n2"), ("pb", "n2"), ("tvb", "p1"),
                                                             ("rob1", "p1"), ("rob2", "p1"), ("sae", "p1"), ("ses", "p1"), ("spm", "p1"), ("sps", "p1"), ("wk", ""))]},
    {"type": "table", "collapse": True, "summary": "展開：同業前瞻 P/E、中位數與子群", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}")] for k in ("pe_fanuc", "pe_nab", "pe_nachi", "pe_daifuku", "pe_nsk", "pe_thk", "pe_nidec", "pe_smc", "pe_med", "pe_ihi", "pe_mhi", "pe_hvy", "w_hvy", "pe_mix", "ntm_w", "pe_self")]
             + [[f"@Val!A{VR[k]}", vv(k, "B", "n2"), "", f"@Val!F{VR[k]}"] for k in ("g1", "g2")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與目標價規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_dcf", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n2"), ("t_tgt", "n2"), ("dps_tgt", "n0"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。折現率調整一列的讀法：基準折現率加上反解值，就是現價隱含的折現率；利益率調整一列的讀法：各分部事業利益率同時加減反解值。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RV0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "sga", "eqo", "opex", "op", "opm", "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opm", "nim", "nig"}
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（十億日圓）× 情境 A／B／C 與事業利益率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 營業利益率（事業利益口徑，右軸）。FY2023–FY2025 實績、FY2026 公司計畫三情境相同（三月期），分化從 FY2027 開始。"},
    {"type": "note", "parts": ["會計口徑：IFRS（公司法定財報準則），未做 Non-GAAP 調整；三月期，FY2026 為二〇二七年三月期（公司稱二〇二六年度）。營業利益採公司的事業利益（含持分法投資損益與其他收支），由六個分部事業利益加調整額合計；毛利與銷管費用的拆分在 FY2026 起為假設值，不影響事業利益。每股數字一律為一拆五後口徑。"]},
    {"type": "table", "caption": "標準損益表（IFRS；十億日圓，EPS 為日圓）：FY2023–FY2025 實績、FY2026 公司計畫、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + ("p1" if k in PCT else "n0" if k == "eps" else "n2" if k == "sh" else "n1") for c in STD] for k in STDROWS]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（十億日圓）", "fmt": "n1", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（事業利益；十億日圓）", "fmt": "n1", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "營業利益率", "fmt": "p1", "rows": {s: pl("opm", s, "F") for s in "ABC"}},
                 {"name": "EPS（日圓）", "fmt": "n0", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣股利（十億日圓；收支關卡用）", "fmt": "n1", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流與股東回饋（十億日圓）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['fcfad']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n1"] * len(STD[3:])}}]}

SCN_FAM = ([(f"inst_fy{y}", "n0") for y in ("26", "27", "28", "29", "30", "31", "32")] + [(k, "p1") for k in ("gsemn", "gseml", "shr", "rcyc", "gaen", "gael", "gesn", "gesl", "ghyn", "ghyl", "gpsn", "gpsl", "grs", "got")]
           + [(f"mtgt_{k}", "p1") for k in ("ae", "rs", "es", "pm", "ps", "ot")])
def rng_tab(cap, keys):
    return {"type": "table", "caption": cap, "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]}
drivers = {"id": "drivers", "title": "驅動因子：六個分部（機器人為命題模組）→ 分部營收 → 分部事業利益 → 合併", "blocks": [
    {"type": "theme", "title": "營收依分部與子列堆疊（十億日圓）與機器人占比：FY2026–FY2032（情境 B）", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("s_robo", "#b4472f"), ("seg_ae", "#0b7a80"), ("seg_es", "#3fa3a8"), ("seg_ps", "#6fc7cb"),
                                                                                         ("s_hydr", "#a8dcde"), ("seg_rs", "#c9c9c9"), ("seg_ot", "#8a8c8c"))],
     "lines": [{"name": [f"@PL!A{B['robsh']}"], "y": pl("robsh", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝五個報告分部與精密機械・ロボット的兩條子列（紅色＝機器人，命題模組），合計等於合併營收；折線＝機器人占合併營收（右軸）。FY2026 為公司計畫。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"] for f, fm in SCN_FAM]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "分部營收推導（情境 B；十億日圓）：分部與子列 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['seg_ae']}-{B['gr']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n1"] * len(STD[3:]), "row_fmt": {str(B["gr"]): {c: "p1" for c in STD[3:]}}}},
    {"type": "table", "caption": "機器人命題模組與分部事業利益（情境 B）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[4:]],
     "rows": [[f"@PL!A{B['instg']}"] + [f"@PL!{c}{B['instg']}|p1" for c in STD[4:]], [f"@PL!A{B['semi']}"] + [f"@PL!{c}{B['semi']}|n1" for c in STD[4:]],
              [f"@PL!A{B['s_robo']}"] + [f"@PL!{c}{B['s_robo']}|n1" for c in STD[4:]],
              [f"@PL!A{B['robsh']}"] + [f"@PL!{c}{B['robsh']}|p1" for c in STD[4:]], [f"@PL!A{B['robop']}"] + [f"@PL!{c}{B['robop']}|p1" for c in STD[4:]]]
             + [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|n1" for c in STD[4:]] for k in ("op_ae", "op_rs", "op_es", "op_pm", "op_ps", "op_ot", "op_adj", "op")]},
    {"type": "h3", "text": "一、機器人（命題模組；半導體向け自設成長＋其餘分野線層級裝機年增 × 份額與價格）"},
    rng_tab("有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", (("gsemn_B", "p1"), ("gseml_B", "p1"), ("shr_B", "p1"), ("rcyc_B", "p1"), ("robx", "n2"), ("oneoff_pm", "n1"), ("mtgt_pm_B", "p1"))),
    {"type": "h3", "text": "二、航太系統（防衛、民航機機身、航空引擎）"},
    rng_tab("有敏感度區間的參數", (("gaen_B", "p1"), ("gael_B", "p1"), ("mtgt_ae_B", "p1"), ("oneoff_ae", "n1"))),
    {"type": "h3", "text": "三、能源與船舶"},
    rng_tab("有敏感度區間的參數", (("gesn_B", "p1"), ("gesl_B", "p1"), ("mtgt_es_B", "p1"))),
    {"type": "h3", "text": "四、動力運動與引擎"},
    rng_tab("有敏感度區間的參數", (("gpsn_B", "p1"), ("gpsl_B", "p1"), ("mtgt_ps_B", "p1"), ("oneoff_ps", "n1"))),
    {"type": "h3", "text": "五、鐵道車輛、油壓機器與其他"},
    rng_tab("有敏感度區間的參數", (("grs_B", "p1"), ("mtgt_rs_B", "p1"), ("ghyn_B", "p1"), ("ghyl_B", "p1"), ("got_B", "p1"), ("mtgt_ot_B", "p1"))),
    {"type": "h3", "text": "六、全公司（利益率調整、現金流、折現）"},
    rng_tab("有敏感度區間的參數", (("g_anc", "p0"), ("adj_r", "p2"), ("madj", "p1"), ("gm_fy26", "p1"), ("eqo_fy26", "n1"), ("sga_el", "n2"), ("eqo_fc", "n1"), ("nci_fc", "n1"), ("nonop", "n1"),
                         ("tax_w", "p0"), ("dwc_fy26", "n1"), ("fc_da", "p1"), ("fc_cx", "p1"), ("fc_wc", "p0"), ("pay_r", "p0"), ("cb_dil", "n0"), ("lease_v", "n1"), ("dlike_k", "n2"), ("inv_k", "n2"),
                         ("stub_fcf", "n1"), ("beta", "n3"), ("erp", "p1"), ("g_cap", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("w_dcf", "p0"), ("pe_med", "n2"), ("pe_hvy", "n2"), ("w_hvy", "p0"))),
    {"type": "table", "collapse": True, "summary": "展開：FY2026 公司計畫（固定輸入）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag"] for k in ("guid_ae", "guid_rs", "guid_es", "guid_hydr", "guid_robo", "guid_ps", "guid_ot", "guid_rev", "guid_op_ae", "guid_op_rs", "guid_op_es",
                                                                   "guid_op_pm", "guid_op_ps", "guid_op_ot", "guid_op_adj", "guid_op", "guid_pbt", "guid_ni", "guid_eps", "guid_da", "guid_cx", "guid_fcf",
                                                                   "guid_semi", "guid_nsemi", "divd_fy26")]}]}

thesis["blocks"].insert(0, dict(pl_sec["blocks"][0]))
RE = wb["對帳"]
QS = find(Q, "航空宇宙システム 營收"); QE = find(Q, "機器人占合併營收")
MD = find(RE, "多角化說明", exact=False)
RE_END = MD - 2
recon = {"id": "recon", "title": "對帳：公司計畫、共識、分部與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{find(RC, '加權目標價 vs 賣方平均目標價')}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1", ""],
                "row_fmt": {str(find(RC, "加權目標價 vs 賣方平均目標價")): {c: "n0" for c in "BCD"},
                            str(find(RC, "FY2027 營業利益率", exact=False)): {c: "p1" for c in "BCD"}, str(find(RC, "FY2030 營業利益率", exact=False)): {c: "p1" for c in "BCD"}}}},
    {"type": "table", "caption": "官方分部與子列：實績與公司計畫（十億日圓）", "head": [f"@Q!{c}2" for c in "ABCDEF"],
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
    {"type": "h3", "text": "「未找到」清單"},
    {"type": "scan", "needle": "未找到", "collapse": True, "summary": "展開：標為「未找到」的項目", "sheets": {"In": ["B", "I"], "Hist": ["A"], "Q": ["A"], "對帳": ["A", "C"]}, "empty": "沒有標為未找到的項目。"}]}

cfg = {"company": "川崎重工業 Kawasaki Heavy Industries", "ticker": "7012.T", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "航太、能源與船舶的利益率回升與現金流能否支持高於現價的目標價；機器人（實體 AI 分部）對結論有多重要",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：航太與能源船舶增產、利益率達公司目標附近、機器人半導體向け延續）"}, {"key": "B", "name": "情境 B（基準）"},
                     {"key": "C", "name": "情境 C（保守：航太延遲、動力運動與油壓回落、半導體與汽車產線投資下行）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
