# 產生 physical_ai/panasonic/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/panasonic/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/panasonic/html.json
# 範本：physical_ai/sony/gen_html_json.py（日本多角化、分部加總；第五批補充第 2 節）。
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

PREF = dict(seg_sl="營收：Smart Life", seg_hvac="營收：HVAC", seg_ew="營收：Electric Works", seg_con="營收：Connect", seg_ind="營收：Industry", s_pai="營收：實體 AI 分部", s_ic="營收：產業與民生電池",
            seg_ene="營收：Energy", seg_auto="營收：Automotive", seg_oth="營收：Other", seg_corp="營收：消去與調整",
            rev="營收（合併）", chk1="檢查：分部合計 − 合併營收", chk2="檢查：能源子列合計", gr="營收年增率", cogs="營業成本", gp="毛利", gm="毛利率",
            opex="營業費用（", aop="調整後營業利益", op="營業利益", opm="營業利益率",
            op_sl="分部利益：Smart Life", op_hvac="分部利益：HVAC", op_ew="分部利益：Electric Works", op_con="分部利益：Connect", op_ind="分部利益：Industry",
            op_pai="分部利益：實體 AI 分部", op_ic="分部利益：產業與民生電池", op_ene="分部利益：Energy", op_auto="分部利益：Automotive", op_oth="分部利益：其他與消去",
            eq="權益法投資損益", oie="其他收益費用淨額",
            fin="業外：", pbt="稅前利益", tax="所得稅", cont="稅後淨利（含非支配）", nci="非支配股東損益", ni="稅後淨利（歸屬母公司）", nim="淨利率",
            sh="股數（", eps="EPS（", nig="淨利年增率", da="折舊攤銷", cx="資本支出", cxi="無形資產投資與新增租賃", dwc="營運資金增加", fcff="FCFF（", div="股利", fcfad="自由現金流扣股利",
            u_tsla="參考：Tesla 交付", u_gwh="參考：北美車用電池出貨", r_pg="參考：車用電池每 GWh", ira="參考：IRA 45X", pai_x="參考：車用電池扣 IRA",
            paish="參考：實體 AI 分部占合併營收", paiop="參考：實體 AI 分部占合併營業利益")
EXACT = {"rev", "gr", "cogs", "gp", "gm", "op", "opm", "pbt", "tax", "nci", "nim", "nig", "da", "cx", "dwc", "div"}
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = dict(hdr=h + 1, **{k: find(P, t, h, exact=(k in EXACT)) for k, t in PREF.items()})
B = PR["B"]
YC = "CDEFGHIJKL"   # PL：C＝FY2023 … L＝FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VR = {k: find(V, t, exact=False) for k, t in dict(
    m_sl="永續法 EV/NOPAT：生活家電", m_hvac="永續法 EV/NOPAT：空調與冷鏈", m_ew="採用倍數：電材", m_con="採用倍數：航空", m_ind="同業 EV/NOPAT（FA", m_ic="同業 EV/NOPAT（電池", m_oth="資本化倍數",
    v_sl="分部價值：Smart Life", v_hvac="分部價值：HVAC", v_ew="分部價值：Electric Works", v_con="分部價值：Connect", v_ind="分部價值：Industry", v_ic="分部價值：產業與民生電池", v_pai="分部價值（DCF）：實體 AI 分部",
    v_oth="分部價值：其他與消去", sum="分部價值合計", disc="− 控股折價", nc="＋淨現金", inv="＋權益法投資", mi="− 非支配股東權益", eq="股權價值", tps="各情境目標價",
    tp="加權目標價（日圓）", pai_ps="實體 AI 分部每股價值", ira_ps="其中 IRA 45X", dcf="DCF 目標價（情境加權", sotw="分部加總目標價", impd="現價隱含的控股折價", dcfs="DCF 情境目標價（整家", sotp="分部加總每股價值（目標時點", cons="市場共識目標價", px="現價（In 頁 px）", up="上檔空間", rt="估值評等（只看上檔空間）",
    gate="收支關卡：", rec="投資建議", dist="距最近級距邊界", bnd="翻轉目標價", pd2="期間：持有", wk="WACC／ke／g", pe="隱含前瞻 P/E", pe1="現價 ÷ 情境 B FY2027 EPS",
    pb="現價 ÷ 每股淨資產", pai1="實體 AI 分部占 FY2026", pai3="實體 AI 分部占 FY2030", pai2="實體 AI 分部占估值", paiw="實體 AI 分部價值由情境 C", tvb="實體 AI 分部 DCF 終值占", tvok="實體 AI 分部 DCF 終值假設",
    tab0="分部表（情境 B）").items()}
VR["gj"] = find(V, "入不敷出判定")
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")
TH = VR["tab0"] + 1   # 分部表表頭
TROWS = list(range(TH + 1, TH + 9))

DK = {k: find(D, t, exact=False) for k, t in dict(ke="ke（股權成本）", e="股權市值 E", dd="負債 D", kd="稅後 kd", wacc="WACC", g="永續成長率 g", ronic="RONIC（整家）", nc="淨現金與投資（2026-09-30）＝", pr="實體 AI 分部折現率").items()}
DPB = find(D, "實體 AI 分部（車用電池）DCF：情境 B", exact=False)
DT = dict(pvx="明確期現值合計", tv="終值（FY2032 年底", pvtv="終值現值", ev="實體 AI 分部企業價值", tgt="實體 AI 分部價值推到目標時點", tvsh="終值占企業價值")
def dsc(k):
    return [f"@DCF!B{find(D, DT[k], find(D, f'實體 AI 分部（車用電池）DCF：情境 {s}', exact=False), exact=False)}" for s in "ABC"]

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
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、折現率固定為某值", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in small(rs) if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True,
                                summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（加權目標價、實體 AI 分部每股價值、估值評等與收支關卡）",
                    "head": [f"@Sens!{c}{SH}" for c in "ABDEFGHI"],
                    "rowgen": {"sheet": "Sens", "rows": f"{SH + 1}-{s_end}", "cols": ["A", "B", "D", "E", "F", "G", "H", "I"], "fmts": ["", "", "n0", "sp1", "n0", "sp1", "", "n1"]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n0"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [f"@Val!A{VR['pai_ps']}", vv("pai_ps", "B", "n0"), ""],
                  [f"@Val!A{VR['dcf']}", vv("dcf", "B", "n0"), ""],
                  [il("px"), iv("px", "n0"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等 ", vv("rt"), "；收支關卡", vv("gj"), "。目標價＝整家現金流折現 ", vv("dcf", "B", "n0"), " 與分部加總 ", vv("sotw", "B", "n0"), " 日圓各半：Industry 占分部價值 ", f"@Val!C{TROWS[4]}|p0", "、Connect ", f"@Val!C{TROWS[3]}|p0",
                 "；車用電池（實體 AI 分部）只占 ", vv("pai2", "B", "p1"), "，其中大部分是美國 IRA 生產抵減，評等不反映實體 AI 前景。只看保守情境為 ", vv("tps", "D", "n0"), " 日圓。"]}

thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：Industry 的同業企業價值倍數中位數（", iv("evx_med_ind", "x1"), "）與利益率、Connect 與 Electric Works 的同業倍數（情境 B Connect ", vv("m_con", "C", "x1"), "、Electric Works ", vv("m_ew", "C", "x1"),
         "）、控股折價（", iv("hold_disc", "p0"), "）與折現率（", f"@DCF!B{DK['wacc']}|p2", "）；車用電池是次要承重項，且大部分價值來自 IRA 生產抵減。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8", " ", "@README!A4"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：整家現金流折現與分部加總各半的加權目標價 ", vv("tp", "B", "n0"), " 日圓，對現價 ", iv("px", "n0"), " 日圓上檔 ", vv("up", "B", "sp1"), "，投資建議", vv("rec"),
         "；兩法分別為 ", vv("dcf", "B", "n0"), " 與 ", vv("sotw", "B", "n0"), " 日圓，現價隱含的控股折價 ", vv("impd", "B", "p0"), "；賣方平均目標價 ", iv("cons_tp", "n0"), " 日圓（只作對照）。"],
        ["多角化：車用電池（實體 AI 分部，推估）占 FY2026 營收 ", vv("pai1", "B", "p1"), "、占估值 ", vv("pai2", "B", "p1"), "，其中 IRA 生產抵減 現值每股約 ", vv("ira_ps", "B", "n0"),
         " 日圓；從保守到樂觀差每股 ", vv("paiw", "B", "n0"), " 日圓。"],
        ["盈利：FY2026 公司預測營收 ", f"@PL!F{B['rev']}|n0", " 十億日圓、營業利益 ", f"@PL!F{B['op']}|n0", "（利益率 ", f"@PL!F{B['opm']}|p1",
         "），兩度上修（Industry 與資料中心電池）；情境 B FY2030 利益率 ", f"@PL!J{B['opm']}|p1", "。"],
        ["現金流充足：情境 B 收支關卡（FY2026–FY2030 自由現金流扣股利合計）", vv("gate", "C", "n0"), " 十億日圓；現價為情境 B FY2027 每股盈餘的 ", vv("pe1", "B", "x1"), " 倍。"],
        "@README!A6"]},
    {"type": "h3", "text": "範圍與多角化說明"},
    {"type": "note", "parts": ["@README!A7"]}]}

valuation = {"id": "valuation", "title": "估值（整家現金流折現＋分部加總）", "blocks": [
    {"type": "bars", "title": "目標價與現價（日圓；豎線＝現價）", "fmt": "n0",
     "items": [{"label": f"@Val!A{VR['tp']}", "value": vv("tp"), "series": 0}, {"label": f"@Val!A{VR['dcf']}", "value": vv("dcf"), "series": 1},
               {"label": f"@Val!A{VR['sotw']}", "value": vv("sotw"), "series": 1},
               {"label": f"@Val!A{VR['cons']}", "value": vv("cons"), "series": 1}],
     "ref": {"label": il("px"), "value": iv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("tp", "n0"), ("pai_ps", "n0"), ("ira_ps", "n0"), ("dcf", "n0"), ("sotw", "n0"), ("impd", "p1"), ("cons", "n0"), ("px", "n0"), ("up", "sp1"), ("rt", ""), ("gj", ""), ("rec", ""), ("dist", "n1"), ("bnd", ""))]},
    {"type": "note", "parts": ["估值邊界：", "@README!A5", "。只看保守情境時情境目標價為 ", vv("tps", "D", "n0"), " 日圓；Electric Works 與 Connect 用四家電機與資訊服務公司的市場倍數；Smart Life、HVAC & CC 缺同口徑同業，用永續法倍數，屬假設。車用電池 DCF 終值檢查：", vv("tvok"), "。"]},
    {"type": "table", "caption": "分部表（情境 B；十億日圓）", "head": [f"@Val!{c}{TH}" for c in "ABCDEF"],
     "rowgen": {"sheet": "Val", "rows": f"{TROWS[0]}-{TROWS[-1]}", "cols": ["A", "B", "C", "D", "E", "F"], "fmts": ["", "n0", "p1", "", "n2", "tag"]}},
    {"type": "table", "caption": "分部加總：三情境（十億日圓；每股為日圓）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3", "@Val!E3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['v_sl']}-{VR['tps']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n0", "n0", "n0", "n0"]}},
    {"type": "table", "collapse": True, "summary": "展開：各分部倍數（三情境）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['m_sl']}-{VR['m_oth']}", "cols": ["A", "B", "C", "D"], "fmts": ["", "n1", "n1", "n1"]}},
    {"type": "table", "caption": "@Val!A" + str(VR["gate"]), "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3"],
     "rows": [[f"@Val!A{VR['gate']}", vv("gate", "B", "n0"), vv("gate", "C", "n0"), vv("gate", "D", "n0")]]},
    {"type": "h3", "text": "折現率（車用電池 DCF、整家 DCF 與永續法倍數共用）"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['pr']}", f"@DCF!B{DK['pr']}|p2"], [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "車用電池（實體 AI 分部）DCF 彙總（十億日圓）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{find(D, DT[k], DPB, exact=False)}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n1"), ("pvtv", "n1"), ("ev", "n1"), ("tgt", "n1"), ("tvsh", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：資產負債與股數輸入", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag"] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("sh_v", "n0"), ("cash_v", "n1"), ("debt_v", "n1"), ("lease_v", "n1"),
                                                                ("tdep_v", "n1"), ("inv_v", "n1"), ("mi_v", "n1"), ("hold_disc", "p0"))]},
    {"type": "table", "caption": "倍數與多角化比重", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("pd2", "n2"), ("pe", "x1"), ("pe1", "x1"), ("pb", "n2"), ("pai1", "p1"), ("pai3", "p1"), ("pai2", "p1"), ("paiw", "n0"), ("tvb", "p1"), ("tvok", ""), ("wk", ""))]},
    {"type": "table", "collapse": True, "summary": "展開：Industry 與電池同業企業價值倍數（EV/NOPAT）與對照", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}")] for k in ("evx_nidec", "evx_keyence", "evx_smc", "evx_q1_ind", "evx_med_ind", "evx_q3_ind", "evx_catl", "evx_sdi", "evx_lges", "evx_q1_bat", "evx_med_bat", "evx_q3_bat", "evw_abb", "evw_mel", "evw_fuj", "evw_nec", "evw_q1", "evw_med", "evw_q3", "px_melco", "px_midea", "pe_self")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與目標價規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n2"), ("t_tgt", "n2"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。控股折價一列為負值時表示需要溢價；折現率調整一列的讀法：基準折現率加上反解值；利益率調整一列：車用電池以外各分部營業利益率同時加減反解值；IRA 一列：生產抵減實拿比例需為多少倍。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RV0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "opex", "aop", "op", "opm", "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opm", "nim", "nig"}
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（十億日圓）× 情境 A／B／C 與營業利益率（情境 B）：FY2024–FY2032", "x": f"@PL!D{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s, "D"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B", "D"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 營業利益率（右軸）。FY2024–FY2025 實績、FY2026 公司預測三情境相同，分化從 FY2027 開始。"},
    {"type": "note", "parts": ["會計口徑：IFRS（公司法定財報準則），未做 Non-GAAP 調整；調整後營業利益為公司定義（營收 − 營業成本 − 銷管費）。三月期，本模型 FY2026 為二〇二七年三月期（公司稱 FY2027）。FY2026 起營業利益＝六個分部與其他的調整後營業利益＋權益法損益＋其他收益費用；毛利的拆分為假設值，不影響營業利益。"]},
    {"type": "table", "caption": "標準損益表（IFRS；十億日圓，EPS 為日圓）：FY2023–FY2025 實績、FY2026 公司預測、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + ("p1" if k in PCT else "n0" if k == "eps" else "n0" if k == "sh" else "n1") for c in STD] for k in STDROWS]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（十億日圓）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（十億日圓）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "營業利益率", "fmt": "p1", "rows": {s: pl("opm", s, "F") for s in "ABC"}},
                 {"name": "EPS（日圓）", "fmt": "n0", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣股利（十億日圓；收支關卡用）", "fmt": "n0", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流與股東回饋（十億日圓）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['fcfad']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n1"] * len(STD[3:])}}]}

SCN_FAM = ([(f"tsla_fy{y}", "n3") for y in ("26", "27", "28", "29", "30", "31", "32")]
           + [(k, "p1") for k in ("shr_d", "mtgt_pai", "sln", "sll", "hvacn", "hvacl", "ewn", "ewl", "conn", "conl", "indn", "indl", "icn", "icl")]
           + [(f"mtgt_{k}", "p1") for k in ("sl", "hvac", "ew", "con", "ind", "ic")] + [(f"pg_{k}", "p1") for k in ("sl", "hvac", "ew", "con")])
def rng_tab(cap, keys):
    return {"type": "table", "caption": cap, "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]}
drivers = {"id": "drivers", "title": "驅動因子：六個分部（實體 AI 為能源事業之下的車用電池）→ 分部營收 → 分部利益 → 合併", "blocks": [
    {"type": "theme", "title": "營收依分部與子列堆疊（十億日圓）與車用電池占比：FY2026–FY2032（情境 B）", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("s_pai", "#b4472f"), ("s_ic", "#e3a18f"), ("seg_ind", "#0b7a80"), ("seg_con", "#3fa3a8"),
                                                                                        ("seg_ew", "#6fc7cb"), ("seg_hvac", "#a8dcde"), ("seg_sl", "#c9c9c9"), ("seg_oth", "#8a8c8c"), ("seg_corp", "#5e5e5e"))],
     "lines": [{"name": [f"@PL!A{B['paish']}"], "y": pl("paish", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝五個報告分部、能源的兩條子列（紅色＝車用電池，實體 AI 分部）、其他與消去（負值），合計等於合併營收；折線＝車用電池占合併營收（右軸）。FY2026 為公司預測。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"] for f, fm in SCN_FAM]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "分部營收推導（情境 B；十億日圓）：分部與子列 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['seg_sl']}-{B['gr']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n1"] * len(STD[3:]), "row_fmt": {str(B["gr"]): {c: "p1" for c in STD[3:]}}}},
    {"type": "table", "caption": "實體 AI 命題模組與分部利益（情境 B）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + fm for c in STD[3:]] for k, fm in (("u_tsla", "n2"), ("u_gwh", "n1"), ("r_pg", "n2"), ("s_pai", "n1"), ("ira", "n1"), ("pai_x", "p1"), ("paish", "p1"), ("paiop", "p1"))]
             + [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|n1" for c in STD[3:]] for k in ("op_sl", "op_hvac", "op_ew", "op_con", "op_ind", "op_pai", "op_ic", "op_ene", "op_oth", "aop", "eq", "oie", "op")]},
    {"type": "h3", "text": "一、車用電池（實體 AI 分部；線二 Tesla 交付 × 份額 × 每 GWh 營收，IRA 生產抵減 單列）"},
    rng_tab("有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", (("gwh_fy26", "n1"), ("dc_fy26", "n0"), ("ic_oth", "n0"), ("ic_fy26", "n0"), ("ic_m26", "p0"), ("ira_cap", "n2"), ("shr_d_B", "p1"), ("asp_dec", "p1"),
                                                         ("mtgt_pai_B", "p1"), ("pai_s2c", "n2"), ("pai_prem", "p1"), ("paix", "n2"))),
    {"type": "table", "collapse": True, "summary": "展開：IRA 生產抵減 法定比例（會計年度加權）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(f"ira_ph_fy{y}"), iv(f"ira_ph_fy{y}", "p1"), f"@In!G{inr('ira_ph_fy' + y)}|tag"] for y in ("26", "27", "28", "29", "30", "31", "32")] + [[il("ira_fy26"), iv("ira_fy26", "n1"), f"@In!G{inr('ira_fy26')}|tag"]]},
    {"type": "h3", "text": "二、Industry（電子元件與 FA）"},
    rng_tab("有敏感度區間的參數", (("indn_B", "p1"), ("indl_B", "p1"), ("mtgt_ind_B", "p1"), ("evx_med_ind", "n2"))),
    {"type": "h3", "text": "三、產業與民生電池（含資料中心儲能）"},
    rng_tab("有敏感度區間的參數", (("icn_B", "p1"), ("icl_B", "p1"), ("mtgt_ic_B", "p1"), ("evx_med_bat", "n2"))),
    {"type": "h3", "text": "四、Connect 與 Electric Works"},
    rng_tab("有敏感度區間的參數", (("conn_B", "p1"), ("conl_B", "p1"), ("mtgt_con_B", "p1"), ("pg_con_B", "p1"), ("ronic_con", "p0"), ("ewn_B", "p1"), ("ewl_B", "p1"), ("mtgt_ew_B", "p1"),
                                  ("pg_ew_B", "p1"), ("ronic_ew", "p0"))),
    {"type": "h3", "text": "五、Smart Life 與 HVAC & CC"},
    rng_tab("有敏感度區間的參數", (("sln_B", "p1"), ("sll_B", "p1"), ("mtgt_sl_B", "p1"), ("pg_sl_B", "p1"), ("ronic_sl", "p0"), ("prem_sl", "p1"), ("hvacn_B", "p1"), ("hvacl_B", "p1"), ("mtgt_hvac_B", "p1"),
                                  ("pg_hvac_B", "p1"), ("ronic_hvac", "p0"), ("prem_hvac", "p1"))),
    {"type": "h3", "text": "六、全公司（費用、現金流、折現、控股折價）"},
    rng_tab("有敏感度區間的參數", (("g_anc", "p0"), ("gm_fy26", "p1"), ("oth_rev26", "n0"), ("oth_g", "p0"), ("eq_fy26", "n0"), ("elim_r", "p1"), ("oth_op", "n0"), ("nonrec", "n0"), ("madj", "p1"),
                                  ("gm_fc", "p1"), ("nonop", "n0"), ("tax_w", "p0"), ("nci_fc", "n0"), ("fc_da", "p1"), ("fc_cx", "p1"), ("fc_int", "p1"), ("fc_rou", "p1"), ("fc_wc", "n2"), ("pay_r", "p0"), ("tdep_v", "n1"), ("inv_v", "n0"),
                                  ("stub_k", "n2"), ("beta", "n3"), ("erp", "p1"), ("g_cap", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("hold_disc", "p0"))),
    {"type": "table", "collapse": True, "summary": "展開：FY2026 公司預測（固定輸入）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n1"), f"@In!G{inr(k)}|tag"] for k in ("guid_sl", "guid_hvac", "guid_ew", "guid_con", "guid_ind", "guid_ene", "guid_rev", "guid_op_sl", "guid_op_hvac", "guid_op_ew",
                                                                   "guid_op_con", "guid_op_ind", "guid_op_ene", "guid_op_oth", "guid_aop", "guid_op", "guid_pbt", "guid_ni", "guid_cx", "guid_da", "divd_fy26")]}]}

thesis["blocks"].insert(0, dict(pl_sec["blocks"][0]))
RE = wb["對帳"]
QS = find(Q, "Smart Life（生活家電） 營收"); QE = find(Q, "子列：產業與民生電池", exact=False)
MD = find(RE, "多角化說明", exact=False)
RE_END = MD - 2
recon = {"id": "recon", "title": "對帳：公司預測、共識、分部與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{find(RC, '現價隱含控股折價', exact=False)}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1", ""],
                "row_fmt": {str(find(RC, "加權目標價 vs 賣方平均目標價")): {c: "n0" for c in "BCD"}, str(find(RC, "整家 DCF vs 分部加總", exact=False)): {c: "n0" for c in "BCD"}}}},
    {"type": "table", "caption": "官方分部：實績與公司預測（十億日圓）", "head": [f"@Q!{c}2" for c in "ABCDEF"],
     "rowgen": {"sheet": "Q", "rows": f"{QS}-{QE}", "cols": ["A", "B", "C", "D", "E", "F"], "fmts": ["", "n1", "n1", "n1", "n1", "tag"]}},
    {"type": "note", "parts": [f"@Q!A{find(Q, '註：', exact=False)}"]},
    {"type": "table", "caption": "多角化說明：實體 AI 分部比重", "head": ["項目", "數值", "說明"],
     "rows": [[f"@對帳!A{MD + i}", f"@對帳!C{MD + i}" + ("|p1" if i <= 3 else "|n0" if i == 4 else ""), f"@對帳!I{MD + i}"] for i in (1, 2, 3, 4, 5)]},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（線二智慧車、線六共用零組件）", "head": [f"@對帳!{c}2" for c in "ABCGI"],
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

cfg = {"company": "Panasonic Holdings パナソニック", "ticker": "6752.T", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "生活家電、空調、電材、Connect、Industry 與電池各分部的利益能否支持高於現價的價值；車用電池（實體 AI 分部，獲利多來自 IRA 生產抵減）對結論有多重要",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：AI 伺服器與資料中心電池延續、Tesla 份額維持）"}, {"key": "B", "name": "情境 B（基準）"},
                     {"key": "C", "name": "情境 C（保守：AI 需求回落、Tesla 份額流失、IRA 生產抵減實拿減少）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
