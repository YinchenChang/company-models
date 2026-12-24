# 產生 physical_ai/hyundai_motor/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/hyundai_motor/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/hyundai_motor/html.json
import glob, json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_hyundai_motor as M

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

LABS = dict(zip(M.KEYS, M.LAB))
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = dict(hdr=h + 1, **{k: find(P, t, h) for k, t in LABS.items()})
B = PR["B"]
YC = "CDEFGHIJKL"
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VT = dict(ind="本業（車輛＋其他）價值", fin="金融分部價值", eq="起亞持股（市值）", pai="實體 AI（Boston Dynamics", nc="＋車輛＋其他淨現金", mi="− 少數股東權益", eqv="股權價值（十億韓元）",
          tps="各情境每股價值", dcfx="DCF 對照：本業 FCFF DCF", tp="加權目標價", tpa="情境 A 目標價", tpb="情境 B 目標價", tpc="情境 C 目標價", dcf="DCF 對照目標價",
          cons="市場共識目標價", px="現價（In 頁 px）", up="上檔空間", rt="估值評等（只看上檔空間）", gate="收支關卡：", rec="投資建議", dist="距最近級距邊界", bnd="翻轉目標價",
          seg="分部", tabsum="股權價值合計", paips="實體 AI 每股價值", paish="實體 AI 占股權價值", paiw="實體 AI 占加權目標價", pairng="實體 AI 價值由情境 C 到情境 A",
          pairev="實體 AI 營收占 FY2030", indsh="本業占股權價值", mul="本業採用倍數", pe="隱含前瞻 P/E", pe1="現價 ÷ 情境 B FY2027 EPS", pe0="現價 ÷ 情境 B FY2026 EPS",
          ncps="車輛＋其他淨現金每股", pd2="期間：持有", wk="本業 WACC／ke", ban="橫幅：評等邊界與分部說明")
VR = {k: find(V, t, exact=False) for k, t in VT.items()}
VR["gj"] = find(V, "入不敷出判定")
VR["seg"] = find(V, "分部", exact=True) + 1
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")
def va(k): return f"@Val!A{VR[k]}"

# ---------------- 敏感度 ----------------
SH = find(SE, "驅動")
s_rows = [r for r in range(SH + 1, SE.max_row + 1) if isinstance(SE.cell(r, 5).value, (int, float))]
lo = [r for r in s_rows if str(SE.cell(r, 1).value).endswith("（低）")]
hi = [r for r in s_rows if str(SE.cell(r, 1).value).endswith("（高）")]
oth = [r for r in s_rows if r not in lo and r not in hi and abs(SE.cell(r, 5).value) >= 0.001]
s_end = max(s_rows)
TOR = {"type": "tornado", "sheet": "Sens", "label_col": "A", "value_col": "E", "fmt": "sp1"}
def big(rs): return [r for r in rs if abs(SE.cell(r, 5).value) >= 0.1]
def small(rs): return [r for r in rs if 0.001 <= abs(SE.cell(r, 5).value) < 0.1]
tiny = [r for r in s_rows if abs(SE.cell(r, 5).value) < 0.001]
def main_tor(side, rs):
    if big(rs):
        return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（變動達兩位數百分比的案例）", rows=",".join(map(str, big(rs))))
    return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（沒有變動達兩位數百分比的案例；列出影響最大者）", rows=",".join(map(str, sorted(rs, key=lambda r: -abs(SE.cell(r, 5).value))[:1])))
sens_blocks = [main_tor("低", lo), main_tor("高", hi),
               {"type": "note", "parts": ["@Sens!A1"]},
               {"type": "kv", "items": [["@Sens!A2", "@Sens!B2|n0"], ["@Sens!C2", "@Sens!D2|n0"], ["@Sens!A4", "@Sens!D4"], ["@Sens!A3", "@Sens!D3"]]}]
if oth:
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、本業資金成本改設", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in small(rs) if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True,
                                summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
if tiny:
    sens_blocks.append({"type": "note", "parts": ["加權目標價變動不到千分之一的案例（實體 AI 在情境 B 價值為零時的多數輸入、2026 年第四季單季輸入等）長條寬度為零，不畫在上方圖中，只列在下方全部案例表。"]})
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（加權目標價、DCF 對照目標價、估值評等與收支關卡）",
                    "head": [f"@Sens!{c}{SH}" for c in "ABDEFGHI"],
                    "rowgen": {"sheet": "Sens", "rows": f"{SH + 1}-{s_end}", "cols": ["A", "B", "D", "E", "F", "G", "H", "I"], "fmts": ["", "", "n0", "sp1", "n0", "sp1", "", "n0"]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[va("tp"), vv("tp", "B", "n0"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [va("tpb"), vv("tpb", "B", "n0"), ""],
                  [va("dcf"), vv("dcf", "B", "n0"), ""],
                  [il("px"), iv("px", "n0"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等 ", vv("rt"), "；收支關卡", vv("gj"), "。", vv("ban"), "評等取決於本業車輛的利益率、同業倍數與淨現金；機器人與自駕持股以集團自己的交易價計，價值很小；市場給的價格可能高很多。"]}

QV, QF, QO = find(Q, "車輛分部營收"), find(Q, "金融分部營收"), find(Q, "其他分部營收", exact=False)
thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "分部加總：情境 B 各分部價值（十億韓元）", "x": f"@Val!A{VR['seg']}:A{VR['tabsum'] - 1}", "fmt": "n0", "stack": False, "pad": 1.2,
     "bars": [{"name": ["情境 B 分部價值"], "y": f"@Val!B{VR['seg']}:B{VR['tabsum'] - 1}", "color": "#0b7a80"}],
     "caption": "本業（車輛＋其他）占分部加總股權價值的大部分；實體 AI（Boston Dynamics、Motional）在情境 B 以集團自己的交易價計，占比很小；少數股東權益為扣除項。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：車輛＋其他營業利益率（FY2028 起情境 B ", iv("indm28_B", "p1"), "）、本業同業企業價值倍數（", iv("evx_med", "n1"), " 倍，三家同業中位數，證據薄）、車輛＋其他淨現金（", iv("nc_ind", "n0"),
         " 十億韓元，公司揭露值未取得）、控股折價（", iv("hold_disc", "p0"), "）。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8", " ", "@README!A4"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：分部加總加權目標價 ", vv("tp", "B", "n0"), " 韓元，對現價 ", iv("px", "n0"), " 韓元上檔 ", vv("up", "B", "sp1"), "，估值評等", vv("rt"), "；投資建議", vv("rec"), "。"],
        ["收支關卡：情境 B 五年車輛＋其他自由現金流加起亞股利、扣股利合計 ", vv("gate", "C", "n0"), " 十億韓元；公司自己的金融以外自由現金流指引也在零附近。"],
        ["實體 AI：情境 B 占股權價值 ", vv("paish", "B", "p1"), "；由保守到樂觀情境，每股價值只變動 ", vv("pairng", "B", "n0"), " 韓元；營收占比 ", vv("pairev", "B", "p2"), "。"],
        ["倍數：現價為模型下一年度每股盈餘的 ", vv("pe1", "B", "x1"), "，加權目標價隱含 ", vv("pe", "B", "x1"), "。"],
        "@README!A6"]},
    {"type": "h3", "text": "範圍與實體 AI 比重"},
    {"type": "note", "parts": ["@README!A7", " ", "@README!A9"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "目標價與現價（韓元；豎線＝現價）", "fmt": "n0",
     "items": [{"label": va("tp"), "value": vv("tp"), "series": 0}, {"label": va("tpa"), "value": vv("tpa"), "series": 2},
               {"label": va("tpb"), "value": vv("tpb"), "series": 2}, {"label": va("tpc"), "value": vv("tpc"), "series": 2},
               {"label": va("dcf"), "value": vv("dcf"), "series": 1}, {"label": va("cons"), "value": vv("cons"), "series": 1}],
     "ref": {"label": il("px"), "value": iv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[va(k), vv(k, "B", f)] for k, f in (("tp", "n0"), ("tpa", "n0"), ("tpb", "n0"), ("tpc", "n0"), ("dcf", "n0"), ("cons", "n0"), ("px", "n0"), ("up", "sp1"), ("rt", ""), ("gj", ""), ("rec", ""), ("dist", "n1"), ("bnd", ""))]},
    {"type": "note", "parts": ["估值邊界：", "@README!A5", " 市場共識目標價為第三季財報前的賣方平均，可能含對機器人子公司的高估值，只作對照。"]},
    {"type": "table", "caption": "分部加總（十億韓元；每股為韓元）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3", "@Val!E3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['ind']}-{VR['tps']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n0", "n0", "n0", "n0"]}},
    {"type": "table", "caption": "分部表（情境 B）：價值、占比、方法與來源標記", "head": [f"@Val!{c}{VR['seg'] - 1}" for c in "ABCDE"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['seg']}-{VR['tabsum']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n0", "p1", "", ""]}},
    {"type": "table", "caption": "實體 AI 比重與倍數", "head": ["項目", "數值"],
     "rows": [[va(k), vv(k, "B", f)] for k, f in (("paips", "n0"), ("paish", "p1"), ("paiw", "p1"), ("pairng", "n0"), ("pairev", "p2"), ("indsh", "p1"), ("mul", "x1"), ("pe", "x1"), ("pe1", "x1"), ("pe0", "x1"), ("ncps", "n0"), ("pd2", "n2"), ("wk", ""))]},
    {"type": "table", "collapse": True, "summary": "展開：本業同業倍數、金融倍數與估值輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in
              (("pe_mob", "n2"), ("pe_den", "n2"), ("pe_toy", "n2"), ("pe_gm", "n2"), ("pe_ford", "n2"), ("pe_med", "n2"), ("ev_mob", "n2"), ("ev_den", "n2"), ("ev_kia", "n2"), ("pe_kia", "n2"), ("evx_med", "n2"), ("kia_px", "n0"), ("kia_sh", "n1"), ("kia_dps", "n0"), ("pefin_B", "n1"), ("rel_k", "n2"), ("nc_ind", "n0"), ("mi_v", "n0"), ("hold_disc", "p0"), ("bd_own", "p0"), ("bd_tx", "n0"), ("mot_own", "p0"),
               ("sh_v", "n2"), ("sh_c", "n2"), ("pref_k", "n2"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型為分部加總，未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RV0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "nonop", "pbt", "tax", "ni", "nim", "nic", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opm", "nim", "nig", "indm", "finm"}
def fm(k): return "p1" if k in PCT else "n0" if k == "eps" else "n2" if k == "sh" else "n1"
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（十億韓元）× 情境 A／B／C 與營業利益率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s, "C"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B", "C"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 營業利益率（右軸）。FY2023–FY2025 為實績，FY2026 為前三季實績加第四季假設，之後三情境分化。"},
    {"type": "note", "parts": ["會計口徑：韓國採用的國際財務報導準則（K-IFRS）合併報表，即 GAAP 口徑，未做 Non-GAAP 調整；公司與市場都以此口徑的營業利益溝通。業外收支以權益法損益（起亞持股）為主。預測期毛利由營業利益加營業費用推回，毛利率是推導值。每股盈餘以普通股加優先股計。"]},
    {"type": "table", "caption": "標準損益表（K-IFRS／GAAP 口徑；十億韓元，每股盈餘為韓元）：FY2023–FY2025 實績、FY2026 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + fm(k) for c in STD] for k in STDROWS]},
    {"type": "table", "caption": "營業利益依分部拆分與業外組成（情境 B；十億韓元）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + fm(k) for c in STD] for k in ("op_ind", "op_fin", "indm", "finm", "eqi", "oth", "mi")]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（十億韓元）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（十億韓元）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "營業利益率", "fmt": "p1", "rows": {s: pl("opm", s, "F") for s in "ABC"}},
                 {"name": "每股盈餘（韓元）", "fmt": "n0", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流加起亞股利扣股利（十億韓元；收支關卡用）", "fmt": "n0", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 車輛＋其他現金流與股東回饋（十億韓元）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['fcfad']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n0"] * len(STD[3:])}}]}

def ffmt(f):
    if f in ("q4op", "eqi") or f.startswith(("ship", "hpx", "rtgb")): return "n0"
    if f.startswith(("peauto", "pefin")): return "n1"
    return "p1"
FAMS = [(f, ffmt(f)) for f, _ in M.FAMS]
def prm(keys):
    return {"type": "table", "caption": "有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]}
DB = M.PCOL
DRB = find(D, "情境 B（基準）：實體 AI", exact=False) + 2
PK = {k: DRB + i for i, k in enumerate(["ship", "units", "hpx", "bd_atl", "bd_oth", "bd_rev", "bd_gp", "bd_opx", "bd_ebit", "bd_nop", "bd_re", "bd_fcff",
                                         "gb", "mot_rev", "mot_cm", "mot_opx", "mot_ebit", "mot_nop", "mot_re", "mot_fcff", "pai_rev", "pai_ebit"])}
DH = DRB - 1
drivers = {"id": "drivers", "title": "驅動因子：分部成長、分部利益率、權益法損益與實體 AI → 營收 → 營業利益 → 淨利", "blocks": [
    {"type": "theme", "title": "營收依官方分部堆疊（十億韓元）與車輛＋其他營業利益率：FY2026–FY2032（情境 B）", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("c_veh", "#0b7a80"), ("c_fin", "#7a5c99"), ("c_oth", "#b4472f"))],
     "lines": [{"name": [f"@PL!A{B['indm']}"], "y": pl("indm", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝車輛、金融、其他三個官方分部，合計等於合併營收；折線＝車輛＋其他營業利益率（右軸），是營業利益與估值的主要來源。FY2023–FY2025 分部營收未取得，不畫。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fmt}", f"@In!E{inr(f + '_scn')}|{fmt}", f"@In!F{inr(f + '_scn')}|{fmt}"] for f, fmt in FAMS]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "分部營收推導（情境 B；十億韓元）：車輛＋金融＋其他 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rowgen": {"sheet": "PL", "rows": f"{B['c_veh']}-{B['gr']}", "cols": ["A"] + STD, "fmts": [""] + ["n0"] * len(STD), "row_fmt": {str(B["gr"]): {c: "p1" for c in STD}}}},
    {"type": "theme", "title": "實體 AI 營收與 EBIT（情境 B；美元百萬）：Boston Dynamics＋Motional，FY2026–FY2035", "x": f"@DCF!B{DH}:K{DH}", "fmt": "n0", "stack": True, "pad": 1.3,
     "bars": [{"name": [f"@DCF!A{PK[k]}"], "y": f"@DCF!B{PK[k]}:K{PK[k]}", "color": c} for k, c in (("bd_rev", "#0b7a80"), ("mot_rev", "#7a5c99"))],
     "lines": [{"name": [f"@DCF!A{PK['pai_ebit']}"], "y": f"@DCF!B{PK['pai_ebit']}:K{PK['pai_ebit']}", "color": "#b4472f", "labels": True}],
     "caption": "營收由人形線的全球出貨與售價、Robotaxi 線的美國訂單金額乘以自設份額推得；折線＝兩家合計 EBIT，情境 B 到明確期末仍為虧損，所以企業價值以零計。"},
    {"type": "table", "caption": "實體 AI 推導（情境 B；美元百萬，另註者除外）", "head": [f"@DCF!A{DH}"] + [f"@DCF!{c}{DH}" for c in "BCDEFGHIJK"],
     "rows": [[f"@DCF!A{PK[k]}"] + [f"@DCF!{c}{PK[k]}|n0" for c in "BCDEFGHIJK"] for k in ("ship", "units", "hpx", "bd_rev", "bd_ebit", "gb", "mot_rev", "mot_ebit", "pai_rev", "pai_ebit")]},
    {"type": "h3", "text": "一、分部成長與 2026 年第四季（情境 B）"},
    prm([("gq4_B", "p1")] + [(f"{fam}_{k}_B", "p1") for fam in ("gnx", "glt") for k, _ in M.SEGS]),
    {"type": "h3", "text": "二、分部利益率、權益法損益與損益結構"},
    prm([("q4op_B", "n0"), ("indm27_B", "p1"), ("indm28_B", "p1"), ("finm_B", "p1"), ("eqi_B", "n0"), ("nonop_q4", "n0"), ("oth_run", "n0"), ("tax_w", "p1"), ("mi_r", "p1")]),
    {"type": "h3", "text": "三、實體 AI（Boston Dynamics、Motional）"},
    prm([("bdsh_B", "p1"), ("bd_ramp27", "p0"), ("bdgm_B", "p0"), ("bd_oth26", "n0"), ("bd_og", "p0"), ("bd_fx26", "n0"), ("bd_own", "p0"), ("motsh_B", "p1"), ("motcm_B", "p0"), ("mot_fx26", "n0"),
         ("mot_own", "p0"), ("pai_s2c", "n1"), ("pai_prem", "p1"), ("fx_usd", "n2"), ("pai_add", "n0")]),
    {"type": "h3", "text": "四、全公司（現金流、淨現金、折現、倍數）"},
    prm([("da_fy26", "n0"), ("capex_fy26", "n0"), ("fc_da", "p1"), ("cx_near", "p1"), ("cx_long", "p1"), ("fc_wc", "p0"), ("payout", "p1"), ("nc_ind", "n0"), ("hold_disc", "p0"), ("pref_k", "n2"),
         ("crp", "p2"), ("beta", "n3"), ("erp", "p1"), ("g_cap", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("evx_med", "n2"), ("pefin_B", "n1")]),
    {"type": "table", "collapse": True, "summary": "展開：前三季實績、基期與固定輸入", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag"] for k in ("act_9m_rev", "act_9m_op", "act_9m_pbt", "act_9m_tax", "act_9m_nic", "act_9m_eqi", "q4b_rev", "q1_veh", "q1_fin", "q1_rev", "q1_finop",
                                                                     "eqi_q4", "mi_v", "sh_v", "sh_c", "rf", "dps_tgt")]
             + [[il(k), iv(k, "p1"), f"@In!G{inr(k)}|tag"] for k in ("opex_r",)]}]}

RE = wb["對帳"]
RE2 = find(RE, "實體 AI 分部比重", exact=False)
RCE = RV0 - 3
recon = {"id": "recon", "title": "對帳：公司目標、賣方預估、官方分部與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{RCE}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n0", "n0", "n0", ""],
                "row_fmt": {str(r): {c: "p1" for c in "BCD"} for r in range(3, RCE + 1) if "率" in str(RC.cell(r, 1).value).split(" vs ")[0] or "年增" in str(RC.cell(r, 1).value).split(" vs ")[0]}}},
    {"type": "table", "caption": "官方報告分部（十億韓元）與分部對帳", "head": [f"@Q!{c}2" for c in "ABCDEF"],
     "rowgen": {"sheet": "Q", "rows": f"{QV}-{find(Q, '車輛＋其他分部營業利益（', exact=False)}", "cols": list("ABCDEF"), "fmts": [""] + ["n1"] * 4 + ["tag"]}},
    {"type": "table", "caption": "分部利益率與營收占比", "head": [f"@Q!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Q", "rows": f"{find(Q, '金融分部營業利益率')}-{find(Q, '金融分部占合併營收')}", "cols": list("ABCDE"), "fmts": [""] + ["p1"] * 4}},
    {"type": "note", "parts": [f"@Q!A{find(Q, '註：', exact=False)}"]},
    {"type": "table", "caption": f"@對帳!A{RE2}", "head": [f"@對帳!{c}{RE2 + 1}" for c in "ABC"],
     "rows": [[f"@對帳!A{r}", f"@對帳!B{r}|" + ("p2" if r - RE2 - 2 in (0,) else "p1" if r - RE2 - 2 in (1, 2, 5) else "n0"), f"@對帳!C{r}"] for r in range(RE2 + 2, RE.max_row)]},
    {"type": "note", "parts": [f"@對帳!A{RE.max_row}"]},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（人形出貨與售價、Robotaxi 訂單金額、自設份額）", "head": [f"@對帳!{c}2" for c in "ABCGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE2 - 2}", "cols": ["A", "B", "C", "G", "I"], "fmts": ["", "", "", "tag", ""]}}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價與倍數的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n0"), ("rf", "p2"), ("pe_self", "n2"), ("cons_tp", "n0"), ("fx_usd", "n2"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。歷史財務主來源為資料商轉載的法定財報與公司業績公告的媒體轉述。"]},
    {"type": "h3", "text": "「未取得」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：標為「未取得」的項目", "sheets": {"In": ["B", "I"], "Hist": ["A", "F"], "Q": ["A"], "對帳": ["A", "C", "I"]}, "empty": "沒有標為未取得的項目。"}]}

cfg = {"company": "現代汽車 Hyundai Motor", "ticker": "005380.KS", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "本業車輛的利益率、同業倍數與淨現金，加上起亞持股，能否支持高於現價的目標價；Boston Dynamics 與 Motional 對結論有多重要",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：利益率回升、倍數取高、人形與自駕放量）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（保守：關稅與匯率壓低利益率、倍數取低）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
