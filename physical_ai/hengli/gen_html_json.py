# 產生 physical_ai/hengli/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/hengli/gen_html_json.py [成品 xlsx]（預設 dist/ 內最新的 xlsx）→ physical_ai/hengli/html.json
import glob, json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
X = sys.argv[1] if len(sys.argv) > 1 else sorted(f for f in glob.glob(os.path.join(HERE, "dist", "*.xlsx")))[-1]
wb = openpyxl.load_workbook(X, data_only=True)
P, V, I, D, SE, RC, TH = wb["PL"], wb["Val"], wb["In"], wb["DCF"], wb["Sens"], wb["Recon"], wb["Thesis"]


def find(ws, text, start=1, col=1, exact=True):
    for r in range(start, ws.max_row + 1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and (v == text if exact else v.startswith(text)):
            return r
    raise KeyError(f"{ws.title}: {text}")


IN = {}
for r in range(4, I.max_row + 1):
    k = I.cell(r, 1).value
    if isinstance(k, str) and k not in IN: IN[k] = r
def iv(k, f=""): return f"@In!E{IN[k]}" + (f"|{f}" if f else "")
def il(k): return f"@In!B{IN[k]}"
def nourl(sh, coord, f=""):
    v = wb[sh][coord].value
    return "（出處含網址，見 xlsx）" if isinstance(v, str) and "http" in v else f"@{sh}!{coord}" + (f"|{f}" if f else "")

# PL 三情境區塊
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm); pre = "" if s == "B" else f"（情境 {s}）"
    lab = lambda t, h=h, pre=pre: find(P, t + pre, h)
    PR[s] = dict(hdr=h + 1, cyl=lab("液壓油缸 營收"), pump=lab("液壓泵閥及馬達 營收"), sys=lab("液壓系統 營收"), oth=lab("配件鑄件及其他（不含人形絲杠）（子列）"),
                 hum=lab("人形機器人用滾柱絲杠（子列）"), parts=lab("配件、鑄件及其他業務 營收"), rev=lab("營收（合併）"),
                 yoy=lab("營收年增率"), cogs=lab("營業成本"), gp=lab("毛利"), gm=lab("毛利率"), opex=lab("營業費用（含稅金及附加、研發；扣除其他收益）"),
                 op=lab("營業利益（資料商口徑）"), opm=lab("營業利益率"),
                 nonop=lab("其他收入淨額（業外：利息、匯兌、公允價值、營業外）"), pbt=lab("稅前利益"), tax=lab("所得稅"),
                 ni=lab("歸屬母公司淨利（資料商淨利＝歸母；少數股東損益未另揭露）"), nim=lab("淨利率"), niy=lab("淨利年增率"), sh=lab("股數（百萬股）"), eps=lab("EPS（元）"),
                 da=lab("折舊攤銷"), cx=lab("資本支出"), fcff=lab("FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）"), gate=lab("FCFF 扣股利（收支）"))
B = PR["B"]
ALL = "CDEFGHIJKL"     # FY2023 … FY2032
FC = "FGHIJKL"         # FY2026 … FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

# Thesis 情境 B 區塊
TB = find(TH, "情境 B")
TR = {k: find(TH, t, TB) for k, t in dict(cyl="液壓油缸", pump="液壓泵閥及馬達", sys="液壓系統", parts="配件、鑄件及其他（不含人形絲杠）", hum="人形機器人用滾柱絲杠 營收",
                                       partsT="配件、鑄件及其他業務 合計", humsh="人形絲杠占合併營收", hsh="人形滾柱絲杠份額", scr="全球人形滾柱絲杠需求（線 4 × 出貨倍數，千支）",
                                       sp="人形用滾柱絲杠單價（美元／支，線 4 隱含）", mkt="全球人形滾柱絲杠市場（百萬元人民幣）").items()}
THDR = 3

VR = {k: find(V, t) for k, t in dict(dcf3="DCF 情境價值推到 12 個月後", eps27="FY2027 EPS（模型）", eps28="FY2028 EPS（模型；目標時點的前瞻 12 個月）", hist="自身倍數法（本公司過去四季 P/E × FY2027 EPS）", cmpu3="Comparable 未調整（同業 P/E × FY2028 EPS）",
                                       cmp3="Comparable（同業法 × 相對倍數係數 與 自身倍數法 加權）", wt="情境目標價：DCF × w ＋ Comparable ×（1 − w）", w="情境權重",
                                       ev="企業價值 EV（百萬元）", tvs="終值占 EV",
                                       dcf="DCF 目標價（情境加權）", cmp="Comparable 目標價（情境加權；同業法與自身倍數法）", cmpu="Comparable 未調整（情境加權）",
                                       tp="加權目標價（DCF 與 Comparable 加權）", px="現價（股價基準日）", cons="市場共識目標價（資料商 23 家平均，頁面 2026-11-24；只作對照）",
                                       up="上檔空間：加權目標價", rt="估值評等（只看上檔空間）", gate="收支關卡：FY2026–FY2030 FCFF 扣股利合計（情境 A／B／C，百萬元）",
                                       gb="入不敷出判定用（情境 B 合計）", gj="入不敷出判定", rec="投資建議", dist="距最近級距邊界（百分點）", upb="升一級所需目標價（上一級邊界）",
                                       a1="DCF 貢獻＝w ×（DCF − 現價）÷ 現價", a2="未調整 Comparable 貢獻＝(1 − w) ×（未調整 − 現價）÷ 現價", a3="相對倍數調整貢獻（自身倍數法相對同業法）",
                                       relnow="本公司現行前瞻倍數 ÷ 同業中位數（資料商 NTM 口徑）", relreq="支持現價所需的相對倍數係數（相對同業法；DCF 不變）",
                                       relflip="評等升一級所需的相對倍數係數（相對同業法）", pei="隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS",
                                       ke="股權成本 ke＝rf＋β ×（ERP＋CRP）", kd="稅後債務成本", wacc="WACC", g="永續成長率 g", ronic="RONIC",
                                       tm="模型折現期間（評價日→目標時點，年）", th="持有期間（股價基準日→目標時點，年；上檔空間不是年化報酬）").items()}
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")

DB = {s: find(D, f"情境 {s}") for s in "ABC"}
DK = {k: t for k, t in dict(pvx="明確期現值合計", tv="終值（FY2032 年底）", pvtv="終值現值", ev="企業價值 EV", nc="淨現金滾到評價日（現金與投資 − 有息負債 − 少數股東權益 ＋ Stub FCFF）",
                                 eq="股權價值", ps="每股價值（評價日，元）", v12="推到目標時點（×（1＋ke）^t − 期間股利）", tvs="終值占 EV").items()}
def dsc(k): return [f"@DCF!B{find(D, DK[k], DB[s])}" for s in "ABC"]

# Sens
s_hdr = find(SE, "驅動")
s_rows = [r for r in range(s_hdr + 1, SE.max_row + 1) if isinstance(SE.cell(r, 6).value, (int, float))]
lo = [r for r in s_rows if str(SE.cell(r, 1).value).endswith("（敏感度低）")]
hi = [r for r in s_rows if str(SE.cell(r, 1).value).endswith("（敏感度高）")]
oth = [r for r in s_rows if r not in lo and r not in hi]
TOR = {"type": "tornado", "sheet": "Sens", "label_col": "A", "value_col": "F", "fmt": "sp1"}
big = lambda rs: [r for r in rs if abs(SE.cell(r, 6).value) >= 0.1]
def main_tor(side, rs):
    b = big(rs)
    if b: return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（變動達兩位數百分比的案例）", rows=",".join(map(str, b)))
    return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（沒有變動達兩位數百分比的案例；列出影響最大者）", rows=str(sorted(rs, key=lambda r: -abs(SE.cell(r, 6).value))[0]))
sens_blocks = [main_tor("低", lo), main_tor("高", hi), {"type": "note", "parts": ["@Sens!A1"]},
               {"type": "kv", "items": [["@Sens!A2", "@Sens!D2"], ["@Sens!A3", "@Sens!D3"]]},
               dict(TOR, title="加權目標價相對基準：情境 B 改為情境 A／C 值、人形出貨倍數、情境權重", rows=",".join(map(str, oth)))]
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in rs if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True, summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（加權目標價、DCF 目標價與估值評等）",
                    "head": [f"@Sens!{c}{s_hdr}" for c in "ACEFGHI"],
                    "rowgen": {"sheet": "Sens", "rows": f"{s_rows[0]}-{s_rows[-1]}", "cols": list("ACEFGHI"), "fmts": ["", "", "n1", "sp1", "n1", "sp1", ""]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

sol0 = find(RC, "反解目標")
SOL1 = sol0 + 1
hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n1"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [f"@Val!A{VR['dcf']}", vv("dcf", "B", "n1"), ""],
                  [f"@Val!A{VR['cmp']}", vv("cmp", "B", "n1"), ""],
                  [il("px"), iv("px", "n2"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等", vv("rt"), "；收支關卡", vv("gj"), "（情境 B 自由現金流扣股利，FY2026–FY2030 合計 ", vv("gb", "B", "n1"),
                 " 百萬元）。營收約九成來自工程機械的油缸與泵閥，人形滾柱絲杠占比不到百分之一；其他輸入不變時，支持現價需要同業前瞻 P/E 中位數達 ", f"@Recon!B{SOL1}|n1",
                 " 倍（基準 ", iv("pe_peer", "n1"), " 倍）。"]}

RD = wb["README"]
thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "合併營收依官方產品分部堆疊（百萬元）與毛利率：FY2023–FY2032（情境 B）", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.3,
     "total": pl("rev"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k), "color": c} for k, c in (("cyl", "#0b7a80"), ("pump", "#6fa8dc"), ("sys", "#8a8c8c"), ("parts", "#c29a2b"))],
     "lines": [{"name": [f"@PL!A{B['gm']}"], "y": pl("gm"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝四個官方產品分部（合計等於合併營收；FY2023 分產品數字未取得）；折線＝毛利率（右軸）。FY2023–FY2025 為實績，FY2026 為一至九月實績加第四季假設，FY2027 起為模型。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A2",
        ["承重變數：情境 B 油缸首年增速 ", iv("gcyl_B", "p0"), "、泵閥及馬達 ", iv("gpump_B", "p0"), "（逐年遞減係數 ", iv("fade", "n2"), "）、FY2030 毛利率 ", iv("gm30_B", "p1"), "；人形絲杠為線模型需求 × 線模型單價 × 情境 B 的 FY2030 份額 ", iv("hs30_B", "p0"), "。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A3"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n1"), " 元（DCF ", vv("dcf", "B", "n1"), "、Comparable ", vv("cmp", "B", "n1"), "），對現價 ", iv("px", "n2"), " 元 ", vv("up", "B", "sp1"),
         "；資料商共識目標價 ", iv("cons_tp", "n1"), " 元（頁面日晚於現價日，只作對照）。"],
        ["人形量級：情境 B 人形絲杠營收由 FY2026 的 ", f"@Thesis!E{TR['hum']}|n0", " 百萬元增至 FY2032 的 ", f"@Thesis!K{TR['hum']}|n0", " 百萬元，占合併營收 ", f"@Thesis!K{TR['humsh']}|p1",
         "，不是估值主軸。"],
        ["倍數：本公司現價對資料商前瞻盈餘的倍數是同業中位數的 ", vv("relnow", "B", "n1"), " 倍；Comparable 要支持現價，相對倍數係數須達 ", vv("relreq", "B", "n1"), "。同業多為日本公司，國內液壓同業只有艾迪精密一家，因此另以本公司十年過去四季本益比中位數作自身倍數法，兩者各半。"],
        "@README!A7"]},
    {"type": "h3", "text": "範圍"},
    {"type": "note", "parts": ["@README!A9"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "四個目標價與現價（元；豎線＝現價）", "fmt": "n1",
     "items": [{"label": f"@Val!A{VR['dcf']}", "value": vv("dcf"), "series": 1}, {"label": f"@Val!A{VR['cmp']}", "value": vv("cmp"), "series": 2},
               {"label": f"@Val!A{VR['tp']}", "value": vv("tp"), "series": 0}, {"label": f"@Val!A{VR['cons']}", "value": vv("cons"), "series": 1}],
     "ref": {"label": f"@Val!A{VR['px']}", "value": vv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("dcf", "n1"), ("cmp", "n1"), ("tp", "n1"), ("cons", "n1"), ("px", "n2"), ("up", "sp1"), ("rt", ""), ("gb", "n1"), ("gj", ""), ("rec", ""), ("dist", "p1"), ("upb", "n1"))]
            },
    {"type": "table", "caption": "情境價值（元／股，目標時點）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@Val!A{VR[k]}"] + [f"@Val!{c}{VR[k]}|{f}" for c in "BCD"] for k, f in (("dcf3", "n1"), ("eps27", "n2"), ("eps28", "n2"), ("cmpu3", "n1"), ("hist", "n1"), ("cmp3", "n1"), ("wt", "n1"), ("w", "p0"))]},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@Val!A{VR[k]}", vv(k, "B", "p2")] for k in ("ke", "kd", "wacc", "ronic", "g")]},
    {"type": "table", "caption": "DCF 彙總（百萬元；每股為元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{find(D, DK[k], DB['B'])}"] + [c + "|" + f for c in dsc(k)] for k, f in (("ev", "n0"), ("nc", "n0"), ("eq", "n0"), ("v12", "n1"), ("tvs", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：DCF 其他項目與折現率組成", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{find(D, DK[k], DB['B'])}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n0"), ("tv", "n0"), ("pvtv", "n0"), ("ps", "n1"))]
             + [[il(k), iv(k, f), "", ""] for k, f in (("rf", "p2"), ("beta", "n2"), ("erp", "p1"), ("crp", "p2"), ("sh_v", "n2"), ("cash_v", "n0"), ("ltinv_v", "n0"))]},
    {"type": "table", "caption": "上檔三段歸因與隱含倍數", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("relnow", "n2"), ("relreq", "n2"), ("relflip", "n2"), ("pei", "n1"), ("tm", "n2"), ("th", "n2"))]},
    {"type": "table", "collapse": True, "summary": "展開：同業前瞻本益比（股價日期見模型 Comp 頁；艾迪精密與四家整機廠為券商報告價）", "head": [f"@Comp!{c}4" for c in "ABEFHJ"],
     "rowgen": {"sheet": "Comp", "rows": "5-18", "cols": list("ABEFHJ"), "fmts": ["", "", "", "n1", "n2", ""]}},
    {"type": "table", "collapse": True, "summary": "展開：權重與目標價規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{IN[k]}|{f}", iv(k, f), f"@In!F{IN[k]}|{f}", f"@In!G{IN[k]}|tag"] for k, f in (("w_dcf", "p0"), ("tp_wA", "p0"), ("tp_wB", "p0"), ("tp_wC", "p0"), ("rel_k", "n2"), ("pe_peer", "n1"), ("pe_hist", "n1"), ("w_hist", "p0"))]}]}

revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價、或落在升一級邊界所需的值，其他輸入不變。負一表示在搜尋區間內無解。"]},
    {"type": "table", "caption": f"@Recon!A{sol0 - 1}", "head": [f"@Recon!{c}{sol0}" for c in "ABCE"],
     "rowgen": {"sheet": "Recon", "rows": f"{sol0 + 1}-{RC.max_row}", "cols": list("ABCE"), "fmts": ["", "n2", "n2", ""]}},
    {"type": "table", "caption": "相對倍數反解", "head": ["項目", "數值"], "rows": [[f"@Val!A{VR[k]}", vv(k, "B", "n2")] for k in ("relnow", "relreq", "relflip")]}]}

STD = list(ALL)
def prow(k, f, lab=None):
    return [lab or f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|{f}" for c in STD]
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（百萬元）× 情境 A／B／C 與營業利益率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：合併營收"], "y": pl("rev", s), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 營業利益率（右軸）。歷史與 FY2026 三情境相同，分化從 FY2027 開始。"},
    {"type": "note", "parts": ["會計口徑：GAAP（中國會計準則），資料商彙整口徑，未做 Non-GAAP 調整。營業利益為資料商口徑；營業費用為「毛利 − 營業利益」，含稅金及附加與研發，銷售、管理、研發細項未取得；稅前利益為資料商以稅前利潤率推算；淨利為歸屬母公司淨利（少數股東損益未另揭露）。利息、匯兌、公允價值變動列在其他收入淨額（業外）。"]},
    {"type": "table", "caption": "標準損益表（GAAP，中國會計準則；百萬元，EPS 為元）：FY2023–FY2025 實績、FY2026 一至九月實績加第四季假設、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [prow("rev", "n1"), prow("yoy", "p1"), prow("cogs", "n1"), prow("gp", "n1"), prow("gm", "p1"), prow("opex", "n1"),
              prow("op", "n1"), prow("opm", "p1"), prow("nonop", "n1"), prow("pbt", "n1"), prow("tax", "n1"), prow("ni", "n1"),
              prow("sh", "n2"), prow("eps", "n2"), prow("nim", "p1"), prow("niy", "p1")]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（百萬元）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（百萬元）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "毛利率", "fmt": "p1", "rows": {s: pl("gm", s, "F") for s in "ABC"}},
                 {"name": "EPS（元）", "fmt": "n2", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣股利（百萬元；收支關卡用）", "fmt": "n0", "rows": {s: pl("gate", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流（百萬元）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in FC],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['gate']}", "cols": ["A"] + list(FC), "fmts": [""] + ["n1"] * len(FC)}}]}

def ptab(caption, keys):
    return {"type": "table", "caption": caption, "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{IN[k]}|{f}", iv(k, f), f"@In!F{IN[k]}|{f}", f"@In!G{IN[k]}|tag"] for k, f in keys]}
SCN = find(I, "情境驅動對照", exact=False) + 1
drivers = {"id": "drivers", "title": "驅動因子：分產品增速 × 毛利率路徑；人形絲杠（線模型需求 × 單價 × 份額）", "blocks": [
    {"type": "theme", "title": "配件、鑄件及其他分部拆成兩條子列（百萬元）與人形絲杠占合併營收：FY2026–FY2032（情境 B）", "x": f"@Thesis!E{THDR}:K{THDR}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": f"@Thesis!E{TR['partsT']}:K{TR['partsT']}",
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": f"@Thesis!E{TR[k2]}:K{TR[k2]}", "color": c} for k, k2, c in (("oth", "parts", "#8a8c8c"), ("hum", "hum", "#c29a2b"))],
     "lines": [{"name": [f"@Thesis!A{TR['humsh']}"], "y": f"@Thesis!E{TR['humsh']}:K{TR['humsh']}", "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝配件、鑄件及其他分部的兩條子列（合計＝分部營收）；折線＝人形絲杠占合併營收（右軸）。人形絲杠為假設值，公司未揭露。"},
    {"type": "note", "parts": ["@Thesis!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{r}", f"@In!D{r}|p1", f"@In!E{r}|p1", f"@In!F{r}|p1"] for r in range(SCN + 1, SCN + 5)]},
    {"type": "table", "caption": "分部營收推導（情境 B；百萬元）：四個官方分部與人形子列 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in FC],
     "rowgen": {"sheet": "PL", "rows": f"{B['cyl']}-{B['yoy']}", "cols": ["A"] + list(FC), "fmts": [""] + ["n1"] * len(FC), "row_fmt": {str(B["yoy"]): {c: "p1" for c in FC}}}},
    {"type": "table", "caption": "命題模組（情境 B）：線模型絲杠需求、單價與份額", "head": [f"@Thesis!A{THDR}"] + [f"@Thesis!{c}{THDR}" for c in "EFGHIJK"],
     "rows": [[f"@Thesis!A{TR[k]}"] + [f"@Thesis!{c}{TR[k]}|{f}" for c in "EFGHIJK"] for k, f in (("scr", "n0"), ("sp", "n0"), ("mkt", "n0"), ("hsh", "p2"))]},
    {"type": "h3", "text": "一、產品分部與人形絲杠"},
    ptab("有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", (("fade", "n2"), ("g_sys", "p0"), ("g_parts", "p0"), ("hu_k", "n1"), ("hum26", "n0"), ("q4g", "p0"), ("sh_cyl26", "p0"), ("sh_pump26", "p0"))),
    {"type": "h3", "text": "二、全公司（損益下半段、現金流、折現）"},
    ptab("有敏感度區間的參數", (("opex26", "p1"), ("opex30", "p1"), ("nonop_q4", "n0"), ("inv_y", "p1"), ("tax_r", "p1"), ("cx26", "n0"), ("cx_r", "p1"),
                              ("nwc_r", "p0"), ("inv_k", "p0"), ("erp", "p1"), ("beta", "n2"), ("wacc_adj", "p1"), ("g_tv", "p1"), ("ronic_sp", "p1"), ("tv_alt", "n0"),
                              ("pe_peer", "n1"), ("rel_k", "n2"), ("w_dcf", "p0"), ("pe_hist", "n1"), ("w_hist", "p0"))),
    {"type": "table", "collapse": True, "summary": "展開：固定輸入（實績錨、換算值、市場資料）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, f), f"@In!G{IN[k]}|tag"] for k, f in (("r9m26", "n0"), ("r_q425", "n0"), ("gm26", "p1"), ("nonop9m", "n0"), ("sh_sys26", "p1"), ("payout", "p0"), ("da26", "p1"),
                                                                ("da_ss", "n2"), ("rf", "p2"), ("crp", "p2"), ("b_own", "n2"), ("b_peer", "n2"), ("kd", "p2"), ("g_cap", "p1"),
                                                                ("debt_v", "n1"), ("nci_v", "n1"), ("fx", "n4"))]}]}

RE = wb["對帳"]
lr_end = find(RC, "反解（整本重算", exact=False) - 2
recon = {"id": "recon", "title": "對帳：實績、券商預測、線模型市場與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}3" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"4-{lr_end}", "cols": list("ABCDE"), "fmts": ["", "n1", "n1", "n1", ""],
                "row_fmt": {str(r): ({c: "p1" for c in "BCD"} if "%" in (RC[f"B{r}"].number_format or "") else {c: "n2" for c in "BCD"} if "0.00" == RC[f"B{r}"].number_format else {})
                            for r in range(4, lr_end + 1) if ("%" in (RC[f"B{r}"].number_format or "") or RC[f"B{r}"].number_format == "0.00")}}},
    {"type": "table", "caption": "@Q!A1", "head": [f"@Q!{c}3" for c in "ABCDEF"],
     "rowgen": {"sheet": "Q", "rows": "4-9", "cols": list("ABCDEF"), "fmts": [""] + ["n2"] * 5}},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（工業機器人、人形、共用零組件線模型）", "head": [f"@對帳!{c}3" for c in "ABCDGI"],
     "rowgen": {"sheet": "對帳", "rows": f"4-{RE.max_row}", "cols": list("ABCDGI"), "fmts": ["", "", "", "", "tag", ""]}}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["build_id", "@Sens!D2"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價與折現率的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!J3"],
     "rows": [[il(k), iv(k, f), f"@In!G{IN[k]}|tag", nourl("In", f"J{IN[k]}")] for k, f in (("px", "n2"), ("rf", "p2"), ("cons_tp", "n2"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A3", "@Risk!B3", "@Risk!C3", "@Risk!D3"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(4, RK.max_row + 1)]},
    {"type": "note", "parts": ["@README!A9"]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未取得」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：標為「未取得」的項目", "sheets": {"In": ["B", "J"], "Comp": ["F", "K"], "對帳": ["A", "C"]}, "empty": "沒有標為未取得的項目。"}]}

cfg = {"company": "恒立液壓（Hengli Hydraulic）", "ticker": "601100.SS", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A2",
       "question": "工程機械液壓件的營收成長與毛利率走勢，能否支持現價；人形滾柱絲杠對估值的貢獻有多大",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：挖掘機週期延續、人形絲杠取得份額）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（保守：週期下行、毛利率下滑）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
