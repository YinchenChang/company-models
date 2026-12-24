# 產生 physical_ai/lg_innotek/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/lg_innotek/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/lg_innotek/html.json
import glob, json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_lg_innotek as M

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
YC = "CDEFGHIJKL"   # PL：C＝FY2023 … L＝FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VT = dict(dcfr="DCF 情境價值推到", cu="Comparable（未調整；", ca="Comparable（× 相對倍數係數，進加權", tps="各情境目標價", tp="加權目標價（韓元）", dcf="DCF 目標價（情境加權）",
          cmp="Comparable 目標價（情境加權；× 相對倍數係數", cmpu="Comparable 目標價（情境加權；未調整", cons="市場共識目標價", px="現價（In 頁 px）", up="上檔空間", rt="估值評等（只看上檔空間）",
          gate="收支關卡：", gj="入不敷出判定", rec="投資建議", dist="距最近級距邊界", bnd="翻轉目標價", a1="上檔三段歸因：DCF 貢獻", a2="上檔三段歸因：未調整 Comparable 貢獻",
          a3="上檔三段歸因：相對倍數調整貢獻", nb="舊做法（全公司套鏡頭同業中位數）時的加權目標價", nbu="舊做法時的上檔空間", nbr="舊做法時的估值評等", na="自身歷史口徑（全公司 ×", nau="自身歷史口徑時的上檔空間", nar="自身歷史口徑時的估值評等", flip="改用自身歷史口徑是否翻轉評等",
          pd2="期間：持有", wk="WACC／ke／g／RONIC", pe="隱含前瞻 P/E", pe1="現價 ÷ 情境 B FY2027 EPS", pe0="現價 ÷ 情境 B FY2026 EPS", pe2="現行前瞻 P/E（資料商 NTM", mul="進加權的 Comparable 倍數",
          hum="實體 AI：機器人與 Robotaxi 相機模組子列占 FY2030 合併營收", humop="實體 AI：子列占 FY2030 營業利益", mbs="移動解決方案（車用通訊", ops="光學解決方案占 FY2026 合併營收",
          pks="封裝解決方案占 FY2027 營業利益", nps="光學＋移動解決方案占 FY2027 營業利益", ban="橫幅：評等邊界與相對倍數說明")
VR = {k: find(V, t, exact=False) for k, t in VT.items()}
VR["gj"] = find(V, "入不敷出判定")
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")
def va(k): return f"@Val!A{VR[k]}"

DB = find(D, "情境 B（基準）")
DK = {k: find(D, t, exact=False) for k, t in dict(ke="ke（股權成本）", e="股權市值 E", dd="負債 D", kd="稅後 kd", wacc="WACC", g="永續成長率 g", ronic="RONIC", nc="淨現金（").items()}
DT = dict(pvx="明確期現值合計", tv="終值（FY2032 年底）", pvtv="終值現值", ev="企業價值 EV", eq="股權價值", psv="每股價值（評價日", d12="DCF 情境價值推到", tvsh="終值占 EV", alt="終值替代法")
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
        "tiles": [[va("tp"), vv("tp", "B", "n0"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [va("dcf"), vv("dcf", "B", "n0"), ""],
                  [va("cmp"), vv("cmp", "B", "n0"), ""],
                  [il("px"), iv("px", "n0"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等 ", vv("rt"), "；收支關卡", vv("gj"), "。", vv("ban"), "評等取決於手機相機模組的薄利能否穩住與載板獲利成長；實體 AI 營收占比低，不是承重項。"]}

QS = find(Q, "光學解決方案營收"); QH = 2
QT = find(Q, "分部營收合計"); QM = find(Q, "合併營業利益率"); QPM = find(Q, "封裝解決方案營業利益率"); QNM = find(Q, "光學＋移動解決方案營業利益率")
thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "分部營收（十億韓元）與合併營業利益率：三個年度", "x": f"@Q!B{QH}:D{QH}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": f"@Q!B{QT}:D{QT}",
     "bars": [{"name": [f"@Q!A{QS+i}"], "y": f"@Q!B{QS+i}:D{QS+i}", "color": c} for i, c in enumerate(("#0b7a80", "#b4472f", "#c9b98f"))],
     "lines": [{"name": [f"@Q!A{QM}"], "y": f"@Q!B{QM}:D{QM}", "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝三個官方分部營收（光學、封裝、移動），折線＝合併營業利益率（右軸）。光學解決方案占營收八成以上，營收成長但利益率逐年下滑。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：光學與移動合計營業利益率（情境 B ", iv("npm_B", "p1"), "）、封裝營業利益率（長期 ", iv("pkm_long_B", "p0"), "）、本益比法採用的倍數（",
         vv("mul", "B", "n1"), " 倍 FY2028 每股盈餘；組裝 ", iv("pe_asm", "n1"), " 倍、載板 ", iv("pe_pkg", "n1"), " 倍）。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8", " ", "@README!A4"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n0"), " 韓元（DCF ", vv("dcf", "B", "n0"), "、Comparable ", vv("cmp", "B", "n0"), "），對現價 ", iv("px", "n0"), " 韓元上檔 ", vv("up", "B", "sp1"),
         "，投資建議", vv("rec"), "；賣方財報後三家平均目標價 ", iv("cons_tp", "n0"), " 韓元（只作對照）。"],
        ["倍數是最大的分歧：全公司都用自身五年倍數時加權目標價 ", vv("na", "B", "n0"), " 韓元（", vv("nar"), "），全公司都用鏡頭同業中位數（舊做法）時 ", vv("nb", "B", "n0"), " 韓元（", vv("nbr"), "）；現價為模型下一年度每股盈餘的 ", vv("pe1", "B", "x1"), "。"],
        ["獲利結構：前三季合併營業利益率 ", f"@Q!H{QM}|p1", "，其中封裝 ", f"@Q!H{QPM}|p1", "、光學與移動合計 ", f"@Q!H{QNM}|p1", "；最近一季合併營業利益率只有 ", f"@Q!G{QM}|p1", "（韓元急升）。"],
        ["實體 AI：情境 B FY2030 機器人與 Robotaxi 相機模組子列只占合併營收 ", vv("hum", "B", "p2"), "；移動解決方案（車用全部）占營收 ", vv("mbs", "B", "p1"), "。結論不靠實體 AI。"],
        "@README!A6"]},
    {"type": "h3", "text": "範圍與實體 AI 比重"},
    {"type": "note", "parts": ["@README!A7", " ", "@README!A9"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "四個目標價與現價（韓元；豎線＝現價）", "fmt": "n0",
     "items": [{"label": va("dcf"), "value": vv("dcf"), "series": 1}, {"label": va("cmp"), "value": vv("cmp"), "series": 2},
               {"label": va("cmpu"), "value": vv("cmpu"), "series": 2},
               {"label": va("tp"), "value": vv("tp"), "series": 0}, {"label": va("cons"), "value": vv("cons"), "series": 1}],
     "ref": {"label": il("px"), "value": iv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[va(k), vv(k, "B", f)] for k, f in (("dcf", "n0"), ("cmp", "n0"), ("cmpu", "n0"), ("tp", "n0"), ("cons", "n0"), ("px", "n0"), ("up", "sp1"), ("rt", ""), ("gj", ""), ("rec", ""), ("dist", "n1"), ("bnd", ""),
                                                  ("na", "n0"), ("nau", "sp1"), ("nar", ""), ("flip", ""), ("nb", "n0"), ("nbu", "sp1"), ("nbr", ""))]},
    {"type": "note", "parts": ["估值邊界：", "@README!A5", "。DCF 以新投資報酬率等於資金成本計；本益比法把組裝與載板分開算：組裝倍數介於自身歷史與舜宇光學之間，載板倍數取六家載板廠中位數；每股盈餘取 FY2028，因為目標價是十二個月後的價格。只看保守情境時情境目標價為 ", vv("tps", "D", "n0"), " 韓元。"]},
    {"type": "table", "caption": "情境目標價（韓元）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3", "@Val!E3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['dcfr']}-{VR['tps']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n0", "n0", "n0", "n0"]}},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "DCF 彙總（十億韓元；每股為韓元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("ev", "n0"), ("eq", "n0"), ("psv", "n0"), ("d12", "n0"), ("tvsh", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：DCF 其他項目與折現率組成", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n0"), ("tv", "n0"), ("pvtv", "n0"), ("alt", "n0"))]
             + [[il(k), iv(k, f), "", ""] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("kd", "p2"), ("sh_v", "n2"), ("cash_v", "n0"), ("debt_v", "n0"), ("lease_v", "n0"))]
             + [[f"@DCF!A{DK['nc']}", f"@DCF!B{DK['nc']}|n0", "", ""], [f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n0", "", ""], [f"@DCF!A{DK['dd']}", f"@DCF!B{DK['dd']}|n0", "", ""]]},
    {"type": "table", "caption": "上檔三段歸因與倍數", "head": ["項目", "數值"],
     "rows": [[va(k), vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("pd2", "n2"), ("mul", "x1"), ("pe", "x1"), ("pe1", "x1"), ("pe0", "x1"), ("pe2", "n2"), ("wk", ""))]},
    {"type": "table", "collapse": True, "summary": "展開：同業前瞻本益比、自身歷史倍數與相對倍數係數", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}")] for k in ("pe_sun", "pe_lar", "pe_gyc", "pe_omn", "pe_med", "pe_hist", "pe_asm", "pe_ibi", "pe_uni", "pe_kin", "pe_nyp", "pe_sem", "pe_ats", "pe_pkg", "rel_k", "pe_self")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與目標價規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_dcf", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n3"), ("t_tgt", "n2"), ("payout", "p0"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RV0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "nonop", "pbt", "tax", "ni", "nim", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opm", "nim", "nig", "pkm"}
def fm(k): return "p1" if k in PCT else "n0" if k == "eps" else "n2" if k == "sh" else "n1"
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（十億韓元）× 情境 A／B／C 與營業利益率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s, "C"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B", "C"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 營業利益率（右軸）。FY2023–FY2025 為實績，FY2026 為前三季實績加第四季假設，之後三情境分化。"},
    {"type": "note", "parts": ["會計口徑：韓國採用的國際財務報導準則（K-IFRS）合併報表，即 GAAP 口徑，未做 Non-GAAP 調整；公司與市場都以此口徑的營業利益溝通。預測期毛利由營業利益加營業費用推回，毛利率是推導值。"]},
    {"type": "table", "caption": "標準損益表（K-IFRS／GAAP 口徑；十億韓元，每股盈餘為韓元）：FY2023–FY2025 實績、FY2026 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + fm(k) for c in STD] for k in STDROWS]},
    {"type": "table", "caption": "營業利益依分部拆分（情境 B；十億韓元）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + fm(k) for c in STD] for k in ("op_pk", "op_np", "pkm")]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（十億韓元）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（十億韓元）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "營業利益率", "fmt": "p1", "rows": {s: pl("opm", s, "F") for s in "ABC"}},
                 {"name": "每股盈餘（韓元）", "fmt": "n0", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣股利（十億韓元；收支關卡用）", "fmt": "n0", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流與股東回饋（十億韓元）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['fcfad']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n0"] * len(STD[3:])}}]}

FAMS = [(f, "n0" if f == "q4op" else "n1" if f.startswith("mkt") else "p1") for f, _ in M.FAMS]
def prm(keys):
    return {"type": "table", "caption": "有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]}
drivers = {"id": "drivers", "title": "驅動因子：三分部成長、分部利益率與機器人／Robotaxi 相機模組 → 營收 → 營業利益", "blocks": [
    {"type": "theme", "title": "營收依分部堆疊（十億韓元）與封裝營業利益率：FY2024–FY2032（情境 B）", "x": f"@PL!D{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "D"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "D"), "color": c} for k, c in (("c_opl", "#0b7a80"), ("hum", "#b4472f"), ("c_pk", "#6fc7cb"), ("c_mb", "#c9b98f"))],
     "lines": [{"name": [f"@PL!A{B['pkm']}"], "y": pl("pkm", "B", "D"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝光學既有產品、機器人與 Robotaxi 相機模組命題子列（紅色，規模極小）、封裝、移動，合計等於合併營收；折線＝封裝解決方案營業利益率（右軸），是營業利益成長的主要來源。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fmt}", f"@In!E{inr(f + '_scn')}|{fmt}", f"@In!F{inr(f + '_scn')}|{fmt}"] for f, fmt in FAMS]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "分部營收推導（情境 B；十億韓元）：光學（既有＋命題子列）＋封裝＋移動 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rowgen": {"sheet": "PL", "rows": f"{B['c_opl']}-{B['gr']}", "cols": ["A"] + STD, "fmts": [""] + ["n0"] * len(STD), "row_fmt": {str(B["gr"]): {c: "p1" for c in STD}, str(B["hum"]): {c: "n1" for c in STD}}}},
    {"type": "table", "caption": "機器人與 Robotaxi 相機模組推導（情境 B）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[4:]],
     "rows": [[f"@PL!A{B['mkt']}"] + [f"@PL!{c}{B['mkt']}|n1" for c in STD[4:]], [f"@PL!A{B['rp']}"] + [f"@PL!{c}{B['rp']}|p0" for c in STD[4:]],
              [f"@PL!A{B['hum']}"] + [f"@PL!{c}{B['hum']}|n1" for c in STD[4:]]]},
    {"type": "h3", "text": "一、分部成長（情境 B）"},
    prm([(f"{fam}_{k}_B", "p0") for fam in ("gq4", "gnx", "glt") for k, _ in SEGS] + [("tail_cust", "p0")]),
    {"type": "h3", "text": "二、分部利益率與損益結構"},
    prm([("q4op_B", "n0"), ("npm_B", "p1"), ("pkm_near_B", "p1"), ("pkm_long_B", "p1"), ("nonop_q4", "n0"), ("nonop_run", "n0"), ("tax_w", "p1")]),
    {"type": "h3", "text": "三、機器人與 Robotaxi 相機模組（命題子列）"},
    prm([("shr_B", "p1"), ("ramp_fy27", "p0"), ("fx_usd", "n2")]),
    {"type": "h3", "text": "四、全公司（現金流、折現、倍數）"},
    prm([("da_fy26", "n0"), ("capex_fy26", "n0"), ("fc_da", "p1"), ("cx_near", "p1"), ("cx_long", "p1"), ("fc_wc", "p0"), ("payout", "p0"), ("crp", "p2"), ("beta", "n3"), ("erp", "p1"), ("g_cap", "p1"),
         ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("w_dcf", "p0"), ("pe_asm", "n2"), ("pe_pkg", "n2"), ("rel_k", "n3")]),
    {"type": "table", "collapse": True, "summary": "展開：前三季實績、基期與固定輸入", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag"] for k in ([f"act_9m_{k}" for k, _ in SEGS] + [f"q4b_{k}" for k, _ in SEGS] +
              ["act_9m_opi", "act_9m_gp", "act_9m_pbt", "act_9m_ni", "act_9m_pkop", "opex_q4", "cash_v", "debt_v", "lease_v", "sh_out", "rf", "kd"])]
             + [[il(k), iv(k, "p1"), f"@In!G{inr(k)}|tag"] for k in ("pk_q4m", "opex_r")]}]}

RE = wb["對帳"]
RE2 = find(RE, "實體 AI 分部比重", exact=False)
recon = {"id": "recon", "title": "對帳：公司目標、賣方預估、官方分部與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{find(RC, '加權目標價 vs 賣方', exact=False)}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n0", "n0", "n0", ""],
                "row_fmt": {str(find(RC, "FY2026 配息率", exact=False)): {c: "p1" for c in "BCD"}}}},
    {"type": "table", "caption": "官方報告分部（光學、封裝、移動；十億韓元）與分部對帳", "head": [f"@Q!{c}2" for c in "ABCDEFGHI"],
     "rowgen": {"sheet": "Q", "rows": f"{QS}-{find(Q, '光學＋移動解決方案營業利益（合併', exact=False)}", "cols": list("ABCDEFGHI"), "fmts": [""] + ["n1"] * 7 + ["tag"]}},
    {"type": "table", "caption": "分部利益率與營收占比", "head": [f"@Q!{c}2" for c in "ABCDEFGH"],
     "rowgen": {"sheet": "Q", "rows": f"{QM}-{find(Q, '移動解決方案占合併營收')}", "cols": list("ABCDEFGH"), "fmts": [""] + ["p1"] * 7}},
    {"type": "note", "parts": [f"@Q!A{find(Q, '註：', exact=False)}"]},
    {"type": "table", "caption": f"@對帳!A{RE2}", "head": [f"@對帳!{c}{RE2 + 1}" for c in "ABC"],
     "rowgen": {"sheet": "對帳", "rows": f"{RE2 + 2}-{RE.max_row - 1}", "cols": ["A", "B", "C"], "fmts": ["", "p2", ""]}},
    {"type": "note", "parts": [f"@對帳!A{RE.max_row}"]},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（相機模組、LiDAR 與人形）", "head": [f"@對帳!{c}2" for c in "ABCGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE2 - 2}", "cols": ["A", "B", "C", "G", "I"], "fmts": ["", "", "", "tag", ""]}}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價與倍數的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n0"), ("rf", "p2"), ("pe_self", "n2"), ("cons_tp", "n0"), ("cons_old", "n0"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。歷史財務主來源為資料商轉載的法定財報，資產負債表為年中數字。"]},
    {"type": "h3", "text": "「未取得」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：標為「未取得」的項目", "sheets": {"In": ["B"], "Hist": ["A"], "Q": ["A"], "對帳": ["A", "C"]}, "empty": "沒有標為未取得的項目。"}]}

cfg = {"company": "LG Innotek", "ticker": "011070.KS", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "手機相機模組的薄利能否穩住、半導體載板能否成為第二個獲利來源，足以支持高於現價的目標價嗎；機器人與 Robotaxi 相機模組對結論有多重要",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：利益率回升、載板快速成長）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（保守：韓元升值壓低營收與利益率）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
