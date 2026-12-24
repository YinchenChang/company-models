# 產生 physical_ai/midea/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/midea/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/midea/html.json
# 範本：physical_ai/khi/gen_html_json.py（同線、多角化）；本模型估值為分部加總（第五批補充第 2 節）。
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

PREF = dict(seg_home="營收：智能家居業務", s_bld="營收：樓宇科技", s_robo="營收：機器人與自動化", s_ind="營收：工業技術", s_inno="營收：其他創新業務",
            seg_b2b="營收：商業及工業解決方案", seg_oth="營收：其他（官方分部", rev="營收（合併）", chk1="檢查：分部合計 − 合併營收", chk2="檢查：子列合計",
            gr="營收年增率", cogs="營業成本", gp="毛利", gm="毛利率", opex="營業費用（", op="營業利益", opm="營業利益率",
            op_robo="分部營業利益：機器人與自動化", op_core="分部營業利益：機器人以外", mrg_core="機器人以外各分部營業利益率",
            fin="業外：", pbt="稅前利益", tax="所得稅", cont="稅後淨利（含少數股東）", nci="少數股東損益", ni="稅後淨利（歸屬母公司）", nim="淨利率",
            sh="股數（", eps="EPS（基本", nig="淨利年增率", da="折舊攤銷", cx="資本支出", dwc="營運資金增加", fcff="FCFF（", div="股利", fcfad="自由現金流扣股利（",
            fcfadx="參考：自由現金流扣股利＋稅後業外", instg="參考：全球工業機器人裝機年增", robsh="參考：機器人與自動化占合併營收", robop="參考：機器人與自動化占合併營業利益",
            rmrg="參考：機器人與自動化營業利益率", robf="參考：機器人與自動化 FCFF")
EXACT = {"rev", "gr", "cogs", "gp", "gm", "op", "opm", "tax", "nci", "nim", "nig", "da", "cx", "dwc", "div"}
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = dict(hdr=h + 1, **{k: find(P, t, h, exact=(k in EXACT)) for k, t in PREF.items()})
B = PR["B"]
YC = "CDEFGHIJKL"
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VR = {k: find(V, t, exact=False) for k, t in dict(
    robo="實體 AI 分部（機器人與自動化）DCF 企業價值", m="機器人以外分部 EV/EBIT 倍數", e="機器人以外分部 FY2027", oth="機器人以外分部企業價值", inv="長期投資（帳面值",
    nc="淨現金（", mi="減：少數股東權益", hd="減：控股折價", eq="股權價值合計", tps="其中：各情境分部加總每股價值", pr="其中：實體 AI 分部每股", po="其中：機器人以外分部每股",
    pc="其中：淨現金", tp="加權目標價", dcfT="DCF 目標價（情境加權", cmpT="Comparable 目標價（情境加權", sotp="其中：分部加總每股價值", peT="其中：同業本益比法（情境加權", gd="DCF 情境價值（整家", e28="FY2028 EPS（模型", pev="同業本益比法：", cp="Comparable 情境目標價", wt="各情境目標價", robt="實體 AI 分部（機器人與自動化）每股價值", otht="機器人以外分部（EV/EBIT）每股價值", cnt="淨現金、長期投資與少數股東每股（情境加權",
    cons="市場共識目標價", px="現價（In 頁 px）", up="上檔空間", rt="估值評等（只看上檔空間）", gate="收支關卡：", rec="投資建議", gx="參考：收支關卡另算",
    dist="距最近級距邊界", bnd="翻轉目標價", pd1="期間：模型折現", pd2="期間：持有", wk="集團 WACC", pe="隱含前瞻 P/E", pe1="現價 ÷ 情境 B FY2027 EPS",
    evx="現價隱含機器人以外分部", pb="現價 ÷ 每股淨資產", tvb="實體 AI 分部 DCF 終值占 EV", rob1="實體 AI 分部（機器人與自動化）占 FY2025", rob1b="實體 AI 分部占 FY2026",
    rob2="實體 AI 分部占估值比重", rob3="實體 AI 分部占營業價值比重", rob4="實體 AI 分部價值由情境 C 到情境 A", rob5="同上，經 Comparable 權重後占加權目標價", rob6="實體 AI 分部占情境 B FY2027",
    th="分部或項目").items()}
VR["gj"] = find(V, "入不敷出判定")
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")

DB = find(D, "情境 B（基準）")
DK = {k: find(D, t, exact=False) for k, t in dict(ke="ke（股權成本）", e="股權市值 E", dd="負債 D", kd="稅後 kd", wacc="集團 WACC", g="永續成長率 g", wr="實體 AI 分部折現率", ronic="RONIC").items()}
DT = dict(pvx="明確期現值合計", tv="終值（FY2032 年底", pvtv="終值現值", ev="企業價值 EV（評價日", evt="企業價值推到目標時點", ps="每股（目標時點", tvsh="終值占 EV", alt="終值替代法")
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
CUT = 0.05
def big(rs): return [r for r in rs if abs(SE.cell(r, 5).value) >= CUT]
def small(rs): return [r for r in rs if abs(SE.cell(r, 5).value) < CUT]
def main_tor(side, rs):
    if big(rs):
        return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（變動達百分之五以上的案例）", rows=",".join(map(str, big(rs))))
    return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（沒有變動達百分之五的案例；列出影響最大者）", rows=",".join(map(str, sorted(rs, key=lambda r: -abs(SE.cell(r, 5).value))[:1])))
sens_blocks = [main_tor("低", lo), main_tor("高", hi),
               {"type": "note", "parts": ["@Sens!A1"]},
               {"type": "kv", "items": [["@Sens!A2", "@Sens!B2|n2"], ["@Sens!C2", "@Sens!D2|n2"], ["@Sens!A4", "@Sens!D4"], ["@Sens!A3", "@Sens!D3"]]}]
if oth:
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、單一方法、β、前版假設、WACC 百分之九", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in small(rs) if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True,
                                summary=f"展開：輸入取{side}值、變動未達百分之五的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（加權目標價、實體 AI 分部每股、估值評等與收支關卡）",
                    "head": [f"@Sens!{c}{SH}" for c in "ABDEFGHI"],
                    "rowgen": {"sheet": "Sens", "rows": f"{SH + 1}-{s_end}", "cols": ["A", "B", "D", "E", "F", "G", "H", "I"], "fmts": ["", "", "n2", "sp1", "n2", "sp1", "", "n1"]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n2"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [f"@Val!A{VR['dcfT']}", vv("dcfT", "B", "n2"), ""],
                  [f"@Val!A{VR['cmpT']}", vv("cmpT", "B", "n2"), ""],
                  [il("px"), iv("px", "n2"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等 ", vv("rt"), "；收支關卡", vv("gj"), "。整家公司現金流折現與同業倍數各半；只用分部加總時，現價隱含其他分部企業價值對營業利益 ", vv("evx", "B", "n1"),
                 " 倍，高於本模型基準。機器人與自動化（KUKA）只占估值 ", vv("rob2", "B", "p0"), "，評等不由實體 AI 決定。"]}

thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：家電等其他分部的企業價值倍數（情境 B ", iv("evm_B", "n1"), " 倍，取海爾智家九月底倍數）、折現率（β ", iv("beta", "n2"), "）、現金類資產計入比例（", iv("cash_k", "p0"),
         "）、其他分部 FY2032 利益率（情境 B ", iv("mtgt_core_B", "p1"), "）、控股折價（", iv("hold_d", "p0"), "）；機器人與自動化不是承重項。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8", " ", "@README!A4"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n2"), " 元（整家公司 DCF ", vv("dcfT", "B", "n2"), "、分部加總 ", vv("sotp", "B", "n2"), "、同業本益比 ", vv("peT", "B", "n2"),
         "），對現價 ", iv("px", "n2"), " 元上檔 ", vv("up", "B", "sp1"), "，投資建議", vv("rec"), "；資料商彙整的賣方平均目標價 ", iv("cons_tp", "n2"), " 元（第三季報前，只作對照）。"],
        ["大型集團：機器人與自動化占 FY2025 營收 ", vv("rob1", "B", "p1"), "、占估值約 ", vv("rob2", "B", "p1"), "；實體 AI 分部價值由保守到樂觀情境，每股只變動 ", vv("rob4", "B", "n2"), " 元。"],
        ["盈利：FY2026 營收 ", f"@PL!F{B['rev']}|n1", " 十億元（前三季營收幾乎持平）、核心營業利益率 ", f"@PL!F{B['opm']}|p1", "；FY2026 淨利含一次性公允價值變動收益，情境 B FY2027 每股盈餘 ",
         f"@PL!G{B['eps']}|n2", " 元。"],
        ["現金：情境 B 收支關卡（FY2026–FY2030 FCFF 扣股利）", vv("gate", "C", "n1"), " 十億元；FCFF 不含利息與投資收益，加回稅後業外後為 ", vv("gx", "B", "n1"), "。"],
        "@README!A6"]},
    {"type": "h3", "text": "範圍與大型集團說明"},
    {"type": "note", "parts": ["@README!A7"]}]}

TH = VR["th"]
valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "各方法、加權目標價與現價（元；豎線＝現價）", "fmt": "n2",
     "items": [{"label": f"@Val!A{VR['dcfT']}", "value": vv("dcfT"), "series": 1}, {"label": f"@Val!A{VR['sotp']}", "value": vv("sotp"), "series": 2},
               {"label": f"@Val!A{VR['peT']}", "value": vv("peT"), "series": 2},
               {"label": f"@Val!A{VR['tp']}", "value": vv("tp"), "series": 0}, {"label": f"@Val!A{VR['cons']}", "value": vv("cons"), "series": 1}],
     "ref": {"label": il("px"), "value": iv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("dcfT", "n2"), ("cmpT", "n2"), ("sotp", "n2"), ("peT", "n2"), ("robt", "n2"), ("otht", "n2"), ("cnt", "n2"), ("tp", "n2"), ("cons", "n2"), ("px", "n2"), ("up", "sp1"), ("rt", ""), ("gj", ""), ("rec", ""), ("dist", "n1"), ("bnd", ""))]},
    {"type": "note", "parts": ["估值邊界：", "@README!A5", "。只看保守情境時每股價值為 ", vv("wt", "D", "n2"), " 元；家電同業倍數是九月下旬至十月底報價，不隨換價更新。"]},
    {"type": "table", "caption": "分部加總、本益比與整家公司 DCF（十億元；每股為元）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3", "@Val!E3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['robo']}-{VR['wt']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1", "n1"],
                "row_fmt": {str(VR[k]): {c: "n2" for c in "BCDE"} for k in ("tps", "pr", "po", "pc", "gd", "e28", "pev", "cp", "wt")}}},
    {"type": "table", "caption": "分部表（情境 B）", "head": [f"@Val!{c}{TH}" for c in "ABCDE"],
     "rowgen": {"sheet": "Val", "rows": f"{TH + 1}-{TH + 7}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n1", "p1", "", "tag"]}},
    {"type": "table", "caption": "@Val!A" + str(VR["gate"]), "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3"],
     "rows": [[f"@Val!A{VR['gate']}", vv("gate", "B", "n1"), vv("gate", "C", "n1"), vv("gate", "D", "n1")]]},
    {"type": "h3", "text": "整家公司與實體 AI 分部 DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['wr']}", f"@DCF!B{DK['wr']}|p2"], [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "實體 AI 分部 DCF 彙總（十億元；每股為元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("ev", "n1"), ("evt", "n1"), ("ps", "n2"), ("tvsh", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：DCF 其他項目與折現率組成", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n1"), ("tv", "n1"), ("pvtv", "n1"), ("alt", "n1"))]
             + [[il(k), iv(k, f), "", ""] for k, f in (("rf", "p2"), ("b_own", "n2"), ("b_peer", "n3"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("rp_robo", "p1"), ("sh_v", "n1"), ("cash_v", "n1"),
                                                     ("tfa_v", "n1"), ("cnca_v", "n1"), ("onca_v", "n1"), ("cash_k", "p0"), ("debt_v", "n1"), ("inv_v", "n1"), ("mi_v", "n1"), ("hold_d", "p0"))]
             + [[f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n1", "", ""], [f"@DCF!A{DK['dd']}", f"@DCF!B{DK['dd']}|n1", "", ""]]},
    {"type": "table", "caption": "倍數、期間與實體 AI 比重", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("pd1", "n2"), ("pd2", "n2"), ("pe", "x1"), ("pe1", "x1"), ("evx", "x1"), ("pb", "n2"), ("tvb", "p1"),
                                                             ("rob1", "p1"), ("rob1b", "p1"), ("rob2", "p1"), ("rob3", "p1"), ("rob4", "n2"), ("rob5", "p1"), ("rob6", "p1"), ("wk", ""))]},
    {"type": "table", "collapse": True, "summary": "展開：倍數錨點（資料商，報價日不是股價基準日，本版起作為倍數依據）", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!I3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", f"@In!I{inr(k)}"] for k in ("ref_ev_hr", "ref_ev_gr", "ref_ev_md", "ref_pe_md")]},
    {"type": "table", "collapse": True, "summary": "展開：倍數、權重與估值規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("evm_A", "n1"), ("evm_B", "n1"), ("evm_C", "n1"), ("evm_adj", "n1"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("pem_A", "n2"), ("pem_B", "n2"), ("pem_C", "n2"), ("w_dcf", "p0"), ("w_pe", "p0"), ("b_min", "n2"), ("rel_k", "n2"), ("t_tgt", "n2"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。倍數調整一列的讀法：三個情境的其他分部倍數同時加上反解值；利益率調整一列的讀法：其他分部核心營業利益率同時加減反解值。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RV0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opm", "nim", "nig"}
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（十億元）× 情境 A／B／C 與核心營業利益率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 核心營業利益率（右軸）。FY2023–FY2025 實績；FY2026 為 前三季實績加第四季假設，三情境相同；分化從 FY2027 開始。"},
    {"type": "note", "parts": ["會計口徑：中國企業會計準則（GAAP；公司法定財報準則），未做 Non-GAAP 調整；十二月決算。營業利益採核心營業利益（營收 − 營業成本 − 稅金及附加 − 銷售、管理、研發費用）；財務收入、投資收益、公允價值變動、其他收益與減值列為業外。FY2026 起毛利與營業費用的拆分為假設值，不影響營業利益。"]},
    {"type": "table", "caption": "標準損益表（GAAP；十億元，EPS 為元）：FY2023–FY2025 實績、FY2026 為 前三季實績加第四季假設、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + ("p1" if k in PCT else "n2" if k == "eps" else "n0" if k == "sh" else "n1") for c in STD] for k in STDROWS]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（十億元）", "fmt": "n1", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "核心營業利益（十億元）", "fmt": "n1", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "營業利益率", "fmt": "p1", "rows": {s: pl("opm", s, "F") for s in "ABC"}},
                 {"name": "EPS（元）", "fmt": "n2", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "FCFF 扣股利（十億元；收支關卡用）", "fmt": "n1", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流與股東回饋（十億元）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['fcfadx']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n1"] * len(STD[3:])}}]}

SCN_FAM = ([(f"inst_fy{y}", "n0") for y in ("26", "27", "28", "29", "30", "31", "32")] + [(k, "p1") for k in ("shr", "rcyc", "mtgt_robo", "g_home", "g_bld", "g_ind", "g_inno", "g_oth", "mtgt_core")]
           + [("evm", "n1")])
def rng_tab(cap, keys):
    return {"type": "table", "caption": cap, "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]}
drivers = {"id": "drivers", "title": "驅動因子：機器人與自動化（命題模組）與其他分部 → 分部營收 → 營業利益 → 分部加總", "blocks": [
    {"type": "theme", "title": "營收依分部與子列堆疊（十億元）與機器人與自動化占比：FY2026–FY2032（情境 B）", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("s_robo", "#b4472f"), ("seg_home", "#0b7a80"), ("s_bld", "#3fa3a8"), ("s_ind", "#6fc7cb"),
                                                                                         ("s_inno", "#a8dcde"), ("seg_oth", "#c9c9c9"))],
     "lines": [{"name": [f"@PL!A{B['robsh']}"], "y": pl("robsh", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝智能家居、其他兩個官方分部與商業及工業解決方案的四條子列（紅色＝機器人與自動化，命題模組），合計等於合併營收；折線＝機器人與自動化占合併營收（右軸）。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"] for f, fm in SCN_FAM]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "分部營收推導（情境 B；十億元）：分部與子列 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['seg_home']}-{B['gr']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n1"] * len(STD[3:]), "row_fmt": {str(B["gr"]): {c: "p1" for c in STD[3:]}}}},
    {"type": "table", "caption": "機器人與自動化命題模組與分部營業利益（情境 B）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[4:]],
     "rows": [[f"@PL!A{B['instg']}"] + [f"@PL!{c}{B['instg']}|p1" for c in STD[4:]], [f"@PL!A{B['s_robo']}"] + [f"@PL!{c}{B['s_robo']}|n1" for c in STD[4:]],
              [f"@PL!A{B['rmrg']}"] + [f"@PL!{c}{B['rmrg']}|p1" for c in STD[4:]], [f"@PL!A{B['op_robo']}"] + [f"@PL!{c}{B['op_robo']}|n2" for c in STD[4:]],
              [f"@PL!A{B['robf']}"] + [f"@PL!{c}{B['robf']}|n2" for c in STD[4:]], [f"@PL!A{B['robsh']}"] + [f"@PL!{c}{B['robsh']}|p1" for c in STD[4:]],
              [f"@PL!A{B['robop']}"] + [f"@PL!{c}{B['robop']}|p1" for c in STD[4:]], [f"@PL!A{B['op_core']}"] + [f"@PL!{c}{B['op_core']}|n1" for c in STD[4:]],
              [f"@PL!A{B['mrg_core']}"] + [f"@PL!{c}{B['mrg_core']}|p1" for c in STD[4:]]]},
    {"type": "h3", "text": "一、機器人與自動化（KUKA；命題模組：線層級裝機年增 × 份額與價格）"},
    rng_tab("有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", (("g_fy26_robo", "p1"), ("shr_B", "p1"), ("rcyc_B", "p1"), ("robx", "n2"), ("m_fy26_robo", "p1"), ("mtgt_robo_B", "p1"),
                                                         ("robo_da", "p1"), ("robo_cx", "p1"), ("robo_wc", "p0"), ("rp_robo", "p1"))),
    {"type": "h3", "text": "二、智能家居業務"},
    rng_tab("有敏感度區間的參數", (("g_home_B", "p1"),)),
    {"type": "h3", "text": "三、商業及工業解決方案的其他子列與「其他」"},
    rng_tab("有敏感度區間的參數", (("g_fy26_bld", "p1"), ("g_bld_B", "p1"), ("g_fy26_ind", "p1"), ("g_ind_B", "p1"), ("g_fy26_inno", "p1"), ("g_inno_B", "p1"), ("g_fy26_oth", "p1"), ("g_oth_B", "p1"))),
    {"type": "h3", "text": "四、全公司（利益率、FY2026 第四季、現金流、分部加總）"},
    rng_tab("有敏感度區間的參數", (("q4_g", "p1"), ("q4_m", "p1"), ("q4_nonop", "n1"), ("gm_fy26", "p1"), ("dwc_fy26", "n1"), ("mtgt_core_B", "p1"), ("madj", "p1"), ("sga_el", "n2"),
                         ("nonop", "n1"), ("tax_w", "p1"), ("nci_fc", "n1"), ("fc_da", "p1"), ("fc_cx", "p1"), ("fc_wc", "p0"), ("pay_r", "p0"), ("cash_k", "p0"), ("hold_d", "p0"),
                         ("evm_B", "n1"), ("evm_adj", "n1"), ("beta", "n3"), ("erp", "p1"), ("g_cap", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1"))),
    {"type": "table", "collapse": True, "summary": "展開：FY2026 錨點（2026 年前三季實績）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag"] for k in ("q9_rev", "q9_rev_py", "q9_core", "q9_pbt", "q9_tax", "q9_nci", "q9_ni", "q9_robo", "q4_rev_py")]}]}

thesis["blocks"].insert(0, dict(pl_sec["blocks"][0]))
RE = wb["對帳"]
QS = find(Q, "智能家居業務 營收"); QE = find(Q, "機器人與自動化占合併營收")
MD = find(RE, "大型集團說明", exact=False)
RE_END = MD - 2
recon = {"id": "recon", "title": "對帳：前三季實績、共識、分部與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{find(RC, '現價隱含機器人以外分部', exact=False)}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "n2", "n2", ""]}},
    {"type": "table", "caption": "官方分部與子列：實績與分部利潤（十億元）", "head": [f"@Q!{c}2" for c in "ABCDEF"],
     "rowgen": {"sheet": "Q", "rows": f"{QS}-{QE}", "cols": ["A", "B", "C", "D", "E", "F"], "fmts": ["", "n1", "n1", "n1", "n1", "tag"],
                "row_fmt": {str(QE): {c: "p1" for c in "BCD"}, str(QE - 1): {c: "p1" for c in "BCD"}}}},
    {"type": "note", "parts": [f"@Q!A{find(Q, '註：', exact=False)}"]},
    {"type": "table", "caption": "大型集團說明：實體 AI 分部（機器人與自動化）比重", "head": ["項目", "數值", "說明"],
     "rows": [[f"@對帳!A{MD + i}", f"@對帳!C{MD + i}" + ("|p1" if i <= 4 else "|n2" if i == 5 else ""), f"@對帳!I{MD + i}"] for i in (1, 2, 3, 4, 5, 6)]},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（工業機器人）", "head": [f"@對帳!{c}2" for c in "ABCGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE_END}", "cols": ["A", "B", "C", "G", "I"], "fmts": ["", "", "", "tag", ""]}}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價與倍數的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n2"), ("rf", "p2"), ("b_own", "n2"), ("ref_ev_md", "n2"), ("cons_tp", "n2"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未找到」清單"},
    {"type": "scan", "needle": "未找到", "collapse": True, "summary": "展開：標為「未找到」的項目", "sheets": {"In": ["B", "I"], "Hist": ["A"], "Q": ["A"], "對帳": ["A", "C"]}, "empty": "沒有標為未找到的項目。"}]}

cfg = {"company": "美的集團 Midea Group", "ticker": "000333.SZ", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "家電本業的盈餘與倍數、加上大額淨現金，能否支持高於現價的價值；KUKA（實體 AI 分部）對結論有多重要",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：家電與企業端業務成長延續、其他分部倍數取區間高端、KUKA 利益率回升）"}, {"key": "B", "name": "情境 B（基準）"},
                     {"key": "C", "name": "情境 C（保守：國內家電放緩、其他分部倍數取區間低端、KUKA 份額流失且利益率偏低）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
