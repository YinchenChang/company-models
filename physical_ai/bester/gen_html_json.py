# 產生 physical_ai/bester/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/bester/gen_html_json.py [成品 xlsx]（預設 dist/ 內最新的 xlsx）→ physical_ai/bester/html.json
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
    PR[s] = dict(hdr=h + 1, tb=lab("渦輪增壓器等傳統汽車零部件營收"), ev=lab("新能源汽車零部件營收"), ot=lab("第三梯次及其他營收"),
                 otx=lab("　其中：既有（智能裝備與工裝、機床用絲杠與導軌、其他業務）"), scr=lab("　其中：機器人絲杠（命題子列）"), rev=lab("營收（合併）"),
                 yoy=lab("營收年增率"), cogs=lab("營業成本"), gp=lab("毛利"), gm=lab("毛利率"), opex=lab("營業費用（FY2024 起：稅金及附加、銷售、管理、研發；FY2023 資料商口徑）"),
                 op=lab("營業利益（核心：毛利 − 營業費用）"), opm=lab("營業利益率"),
                 nonop=lab("其他收入淨額（其他收益、投資收益、財務費用、減值、營業外）"), pbt=lab("稅前利益"), tax=lab("所得稅"), nit=lab("稅後淨利（含少數股東）"),
                 nci=lab("少數股東損益"), ni=lab("歸屬母公司淨利"), nim=lab("淨利率"), niy=lab("淨利年增率"), sh=lab("股數（百萬股；現行總股本）"), eps=lab("EPS（元；現行總股本）"),
                 da=lab("折舊攤銷"), cx=lab("資本支出"), fcff=lab("FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）"), gate=lab("FCFF 扣股利（收支）"))
B = PR["B"]
ALL = "CDEFGHIJKL"     # FY2023 … FY2032
FC = "FGHIJKL"         # FY2026 … FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

# Thesis 情境 B 區塊
TB = find(TH, "情境 B")
TR = {k: find(TH, t, TB) for k, t in dict(price="滾柱絲杠均價（元／根）", dem="全球人形滾柱絲杠需求（線 4 × 倍數，千根）", mkt="全球人形滾柱絲杠市場（百萬元，本公司單價口徑）",
                                       sh="本公司人形絲杠份額", scr="機器人絲杠營收", units="本公司人形絲杠隱含出貨（千根）", evg="新能源汽車零部件年增", ev="新能源汽車零部件營收",
                                       otx="第三梯次及其他（既有）營收", ot="第三梯次及其他營收（既有＋機器人絲杠）", tb="渦輪增壓器等傳統汽車零部件營收", tot="合併營收", scrsh="機器人絲杠占合併營收").items()}
THDR = 3

VR = {k: find(V, t) for k, t in dict(dcf3="DCF 情境價值推到 12 個月後", eps27="FY2027 EPS（模型）", cmpu3="Comparable 未調整（同業 P/E × 目標時點起 12 個月 EPS）",
                                       cmp3="Comparable（× 相對倍數係數）", wt="情境目標價：DCF × w ＋ Comparable ×（1 − w）", w="情境權重",
                                       ev="企業價值 EV（百萬元）", tvs="終值占 EV",
                                       dcf="DCF 目標價（情境加權）", cmp="Comparable 目標價（情境加權；同業 P/E × 相對倍數係數）", cmpu="Comparable 未調整（情境加權）",
                                       tp="加權目標價（DCF 與 Comparable 加權）", px="現價（股價基準日）",
                                       up="上檔空間：加權目標價", rt="估值評等（只看上檔空間）", gate="收支關卡：FY2026–FY2030 FCFF 扣股利合計（情境 A／B／C，百萬元）",
                                       gb="入不敷出判定用（情境 B 合計）", gj="入不敷出判定", rec="投資建議", dist="距最近級距邊界（百分點）", upb="升一級所需目標價（上一級邊界）",
                                       a1="DCF 貢獻＝w ×（DCF − 現價）÷ 現價", a2="未調整 Comparable 貢獻＝(1 − w) ×（未調整 − 現價）÷ 現價", a3="相對倍數調整貢獻",
                                       relnow="本公司現行前瞻倍數 ÷ 同業中位數（同為模型 FY2027 EPS 口徑）", relreq="支持現價所需的相對倍數係數（DCF 不變）",
                                       relflip="評等升一級所需的相對倍數係數", pei="隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", penow="現價 ÷ 情境 B FY2027 EPS", dnb="降一級門檻目標價（下一級邊界）",
                                       ke="股權成本 ke＝rf＋β ×（ERP＋CRP）", kd="稅後債務成本", wacc="WACC", g="永續成長率 g", ronic="RONIC",
                                       tm="模型折現期間（評價日→目標時點，年）", th="持有期間（股價基準日→目標時點，年；上檔空間不是年化報酬）").items()}
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")

DB = {s: find(D, f"情境 {s}") for s in "ABC"}
DK = {k: t for k, t in dict(pvx="明確期現值合計", tv="終值（FY2032 年底）", pvtv="終值現值", ev="企業價值 EV", nc="淨現金滾到評價日（現金＋長期股權投資 − 有息負債 − 少數股東權益 ＋ Stub FCFF）",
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
               dict(TOR, title="加權目標價相對基準：情境 B 改為情境 A／C 值、絲杠需求放大、WACC 調高、絲杠歸零、情境權重", rows=",".join(map(str, oth)))]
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
W9 = find(RC, "WACC 改為 9% 時", exact=False)
S0 = find(SE, "機器人絲杠歸零", exact=False)
hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n1"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [f"@Val!A{VR['dcf']}", vv("dcf", "B", "n1"), ""],
                  [f"@Val!A{VR['cmp']}", vv("cmp", "B", "n1"), ""],
                  [il("px"), iv("px", "n2"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等", vv("rt"), "；收支關卡", vv("gj"), "（情境 B 自由現金流扣股利，FY2026–FY2030 合計 ", vv("gb", "B", "n1"),
                 " 百萬元）。營收約四分之三來自渦輪增壓器核心零部件；現價約為模型 FY2027 盈餘的 ", vv("penow", "B", "n1"), " 倍，同業中位數 ", iv("pe_peer", "n1"),
                 " 倍。人形絲杠仍在樣品階段，把絲杠歸零目標價只變動 ", f"@Sens!F{S0}|sp1", "。"]}

RD = wb["README"]
SEGC = (("tb", "#0b7a80"), ("ev", "#7fb8bb"), ("ot", "#c29a2b"))
thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "合併營收依三個梯次堆疊（百萬元）與毛利率：FY2026–FY2032（情境 B）", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.3,
     "total": pl("rev", c1="F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, c1="F"), "color": c} for k, c in SEGC],
     "lines": [{"name": [f"@PL!A{B['gm']}"], "y": pl("gm", c1="F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝渦輪增壓器等傳統汽車零部件、新能源汽車零部件、第三梯次及其他（含機器人絲杠；合計等於合併營收）；折線＝毛利率（右軸）。FY2026 為一至九月實績加第四季假設，分梯次為假設值。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A2",
        ["承重變數：同業前瞻本益比中位數 ", iv("pe_peer", "n1"), " 倍、加權平均資金成本 ", vv("wacc", "B", "p2"), "、情境 B 的 FY2030 毛利率 ", iv("gm_fy30_B", "p1"), "、傳統汽車零部件年增 ", iv("g_tb_B", "p0"),
         "；絲杠側為人形線模型的全球人形絲杠需求與情境 B 的 2030 年份額 ", iv("sh30_B", "p0"), "。"],
        "@README!A10"]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A3"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n1"), " 元（DCF ", vv("dcf", "B", "n1"), "、同業本益比 ", vv("cmp", "B", "n1"), "），對現價 ", iv("px", "n2"), " 元 ", vv("up", "B", "sp1"),
         "；", f"@Recon!A{W9}", "：", f"@Recon!B{W9}|n1", "，", f"@Recon!E{W9}", "。"],
        ["本益比：現價是模型 FY2027 盈餘的 ", vv("penow", "B", "n1"), " 倍，同業中位數 ", iv("pe_peer", "n1"), " 倍；支持現價需要相對倍數係數 ", vv("relreq", "B", "n2"), "。"],
        ["絲杠量級：情境 B 的機器人絲杠營收由 FY2026 的 ", f"@Thesis!E{TR['scr']}|n1", " 百萬元增至 FY2030 的 ", f"@Thesis!I{TR['scr']}|n0", " 百萬元，占合併營收 ", f"@Thesis!I{TR['scrsh']}|p1",
         "；評等升一級需要全球人形絲杠需求達人形線模型基準的 ", f"@Recon!B{SOL1}|n1", " 倍。"],
        "@README!A7"]},
    {"type": "h3", "text": "範圍"},
    {"type": "note", "parts": ["@README!A9"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "三個目標價與現價（元；豎線＝現價）", "fmt": "n1",
     "items": [{"label": f"@Val!A{VR['dcf']}", "value": vv("dcf"), "series": 1}, {"label": f"@Val!A{VR['cmp']}", "value": vv("cmp"), "series": 2},
               {"label": f"@Val!A{VR['tp']}", "value": vv("tp"), "series": 0}],
     "ref": {"label": f"@Val!A{VR['px']}", "value": vv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("dcf", "n1"), ("cmp", "n1"), ("tp", "n1"), ("px", "n2"), ("up", "sp1"), ("rt", ""), ("gb", "n1"), ("gj", ""), ("rec", ""), ("dist", "p1"), ("upb", "n1"))]
             + [[f"@Recon!A{W9}", f"@Recon!B{W9}|n1"], ["同一案例的評等與折現率", f"@Recon!E{W9}"]]},
    {"type": "table", "caption": "情境價值（元／股，目標時點）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@Val!A{VR[k]}"] + [f"@Val!{c}{VR[k]}|{f}" for c in "BCD"] for k, f in (("dcf3", "n1"), ("eps27", "n2"), ("cmpu3", "n1"), ("cmp3", "n1"), ("wt", "n1"), ("w", "p0"))]},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@Val!A{VR[k]}", vv(k, "B", "p2")] for k in ("ke", "kd", "wacc", "ronic", "g")]},
    {"type": "table", "caption": "DCF 彙總（百萬元；每股為元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{find(D, DK[k], DB['B'])}"] + [c + "|" + f for c in dsc(k)] for k, f in (("ev", "n0"), ("nc", "n0"), ("eq", "n0"), ("v12", "n1"), ("tvs", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：DCF 其他項目與折現率組成", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{find(D, DK[k], DB['B'])}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n0"), ("tv", "n0"), ("pvtv", "n0"), ("ps", "n1"))]
             + [[il(k), iv(k, f), "", ""] for k, f in (("rf", "p2"), ("beta", "n2"), ("erp", "p1"), ("crp", "p2"), ("sh_v", "n2"), ("cash_v", "n0"), ("ltinv_v", "n0"), ("debt_v", "n0"), ("nci_v", "n0"))]},
    {"type": "table", "caption": "上檔三段歸因與隱含倍數", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("penow", "n1"), ("relnow", "n2"), ("relreq", "n2"), ("relflip", "n2"), ("pei", "n1"), ("tm", "n2"), ("th", "n2"))]},
    {"type": "table", "collapse": True, "summary": "展開：同業前瞻本益比（股價皆為股價基準日收盤）", "head": [f"@Comp!{c}4" for c in "ABEFHJ"],
     "rowgen": {"sheet": "Comp", "rows": "5-15", "cols": list("ABEFHJ"), "fmts": ["", "", "", "n1", "n2", ""]}},
    {"type": "table", "collapse": True, "summary": "展開：同業倍數彙總", "head": ["項目", "數值"],
     "rows": [[f"@Comp!A{r}", f"@Comp!F{r}|n2"] for r in (17, 19, 20, 21)]},
    {"type": "table", "collapse": True, "summary": "展開：權重與目標價規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{IN[k]}|{f}", iv(k, f), f"@In!F{IN[k]}|{f}", f"@In!G{IN[k]}|tag"] for k, f in (("w_dcf", "p0"), ("tp_wA", "p0"), ("tp_wB", "p0"), ("tp_wC", "p0"), ("rel_k", "n2"), ("pe_peer", "n1"))]}]}

revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價、或落在升降一級邊界所需的值，其他輸入不變。負一表示在搜尋區間內無解。"]},
    {"type": "table", "caption": f"@Recon!A{sol0 - 1}", "head": [f"@Recon!{c}{sol0}" for c in "ABCE"],
     "rowgen": {"sheet": "Recon", "rows": f"{sol0 + 1}-{RC.max_row}", "cols": list("ABCE"), "fmts": ["", "n3", "n3", ""]}},
    {"type": "table", "caption": "相對倍數反解", "head": ["項目", "數值"], "rows": [[f"@Val!A{VR[k]}", vv(k, "B", "n2")] for k in ("relnow", "relreq", "relflip")]}]}

STD = list(ALL)
def prow(k, f, lab=None):
    return [lab or f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|{f}" for c in STD]
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（百萬元）× 情境 A／B／C 與淨利率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：合併營收"], "y": pl("rev", s), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['nim']}", "（情境 B）"], "y": pl("nim"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 淨利率（右軸；歸屬母公司淨利除以營收）。歷史與 FY2026 三情境相同，分化從 FY2027 開始。"},
    {"type": "note", "parts": ["會計口徑：GAAP（中國會計準則），未做 Non-GAAP 調整，因為公司與市場都以此口徑溝通。歷史三年取自資料商標準化報表；FY2026 起為公司季報口徑（營業費用＝稅金及附加、銷售、管理、研發四項），兩者費用歸類不同。營業利益為本模型的核心口徑（毛利減營業費用），不含其他收益、投資收益、財務費用與減值，這些合計列在其他收入淨額。每股盈餘以現行總股本計算，歷史年度同一股本回溯。分梯次營收只有 FY2025；機器人絲杠歷史營收未揭露（二〇二六年上半年樣品營收見對帳）。"]},
    {"type": "table", "caption": "標準損益表（GAAP，中國會計準則；百萬元，EPS 為元）：FY2023–FY2025 實績、FY2026 一至九月實績加第四季假設、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [prow("tb", "n1"), prow("ev", "n1"), prow("ot", "n1"), prow("otx", "n1"), prow("scr", "n1"), prow("rev", "n1"), prow("yoy", "p1"), prow("cogs", "n1"), prow("gp", "n1"), prow("gm", "p1"), prow("opex", "n1"),
              prow("op", "n1"), prow("opm", "p1"), prow("nonop", "n1"), prow("pbt", "n1"), prow("tax", "n1"), prow("nit", "n1"), prow("nci", "n1"), prow("ni", "n1"),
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
drivers = {"id": "drivers", "title": "驅動因子：分梯次營收推導、傳統汽車零部件年增、人形絲杠需求 × 份額 × 單價", "blocks": [
    {"type": "theme", "title": "第三梯次及其他：既有與機器人絲杠（百萬元）及絲杠占合併營收：FY2026–FY2032（情境 B）", "x": f"@Thesis!E{THDR}:K{THDR}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": f"@Thesis!E{TR['ot']}:K{TR['ot']}",
     "bars": [{"name": [f"@Thesis!A{TR[k]}"], "y": f"@Thesis!E{TR[k]}:K{TR[k]}", "color": c} for k, c in (("otx", "#0b7a80"), ("scr", "#c29a2b"))],
     "lines": [{"name": [f"@Thesis!A{TR['scrsh']}"], "y": f"@Thesis!E{TR['scrsh']}:K{TR['scrsh']}", "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝第三梯次既有業務與機器人絲杠，合計等於第三梯次及其他營收；折線＝機器人絲杠占合併營收（右軸）。絲杠仍在樣品階段，FY2026 為假設值。"},
    {"type": "note", "parts": ["@Thesis!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{r}", f"@In!D{r}|p1", f"@In!E{r}|p1", f"@In!F{r}|p1"] for r in range(SCN + 1, SCN + 4)]},
    {"type": "table", "caption": "分梯次營收推導（情境 B，百萬元）：三個分部加總為合併營收", "head": [f"@Thesis!A{THDR}"] + [f"@Thesis!{c}{THDR}" for c in "EFGHIJK"],
     "rows": [[f"@Thesis!A{TR[k]}"] + [f"@Thesis!{c}{TR[k]}|{f}" for c in "EFGHIJK"] for k, f in (("tb", "n0"), ("evg", "p1"), ("ev", "n0"), ("otx", "n0"), ("scr", "n1"), ("ot", "n0"), ("tot", "n0"), ("scrsh", "p2"))]},
    {"type": "table", "caption": "機器人絲杠命題模組（情境 B）：人形線模型需求、單價、市場與份額", "head": [f"@Thesis!A{THDR}"] + [f"@Thesis!{c}{THDR}" for c in "EFGHIJK"],
     "rows": [[f"@Thesis!A{TR[k]}"] + [f"@Thesis!{c}{TR[k]}|{f}" for c in "EFGHIJK"] for k, f in (("dem", "n0"), ("price", "n0"), ("mkt", "n0"), ("sh", "p2"), ("scr", "n1"), ("units", "n1"))]},
    {"type": "h3", "text": "一、機器人絲杠"},
    ptab("有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", (("scr_fy26", "n1"), ("asp_fy26", "n0"), ("pdr", "p0"), ("hu_k", "n1"))),
    {"type": "h3", "text": "二、汽車零部件本業與 FY2026 錨"},
    ptab("有敏感度區間的參數", (("g_q4", "p0"), ("g_ev_fy26", "p0"), ("g_ot_fy26", "p0"), ("g_ev", "p0"), ("g_fade", "n1"), ("g_oth", "p0"))),
    {"type": "h3", "text": "三、全公司（毛利率、損益下半段、現金流、折現）"},
    ptab("有敏感度區間的參數", (("gm_adj", "p1"), ("opex_r_fy26", "p1"), ("opex_r_fy30", "p1"), ("nonop_r_fy26", "p2"), ("nonop_r", "p2"), ("tax_r", "p1"), ("nci_r", "p1"), ("capex_fy26", "n0"), ("cx_r", "p1"),
                              ("nwc_r", "p0"), ("erp", "p1"), ("beta", "n2"), ("wacc_adj", "p1"), ("g_tv", "p1"), ("ronic_sp", "p1"), ("tv_alt", "n0"),
                              ("pe_peer", "n1"), ("rel_k", "n2"), ("w_dcf", "p0"))),
    {"type": "table", "collapse": True, "summary": "展開：固定輸入（實績錨、市場資料、券商預測）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, f), f"@In!G{IN[k]}|tag"] for k, f in (("rev_9m_fy26", "n0"), ("g_9m_fy26", "p1"), ("gm_fy26", "p1"),
                                                                ("payout", "p1"), ("da_r_fy26", "p1"), ("da_ss", "n2"), ("rf", "p2"), ("crp", "p2"), ("b_own", "n2"),
                                                                ("b_peer", "n2"), ("kd", "p2"), ("g_cap", "p1"), ("sh_v", "n2"), ("cash_v", "n0"), ("ltinv_v", "n0"), ("debt_v", "n0"), ("nci_v", "n0"),
                                                                ("stub_frac", "n2"), ("brk_zs_rev_fy26", "n0"), ("brk_zs_rev_fy27", "n0"), ("brk_cj_rev_fy27", "n0"), ("brk_hc_ni_fy26", "n0"), ("brk_hc_ni_fy27", "n0"),
                                                                ("brk_hc_ni_fy28", "n0"), ("brk_zs_ni_fy27", "n0"), ("brk_hc_tp", "n1"), ("brk_sa_tp", "n2"))]}]}

RE = wb["對帳"]
lr_end = find(RC, "反解（整本重算", exact=False) - 2
recon = {"id": "recon", "title": "對帳：實績、券商預測、線模型與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}3" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"4-{lr_end}", "cols": list("ABCDE"), "fmts": ["", "n1", "n1", "n1", ""],
                "row_fmt": {str(r): ({c: "p1" for c in "BCD"} if "%" in (RC[f"B{r}"].number_format or "") else {c: "n2" for c in "BCD"} if "0.00" == RC[f"B{r}"].number_format else {})
                            for r in range(4, lr_end + 1) if ("%" in (RC[f"B{r}"].number_format or "") or RC[f"B{r}"].number_format == "0.00")}}},
    {"type": "table", "caption": "@Q!A1", "head": [f"@Q!{c}3" for c in "ABCDEF"],
     "rowgen": {"sheet": "Q", "rows": "4-18", "cols": list("ABCDEF"), "fmts": [""] + ["n2"] * 5, "row_fmt": {"6": {c: "p1" for c in "BCDEF"}}}},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（人形線、共用零組件線）與實體 AI 分部比重", "head": [f"@對帳!{c}3" for c in "ABCDGI"],
     "rowgen": {"sheet": "對帳", "rows": f"4-{RE.max_row}", "cols": list("ABCDGI"), "fmts": ["", "", "", "", "tag", ""],
                "row_fmt": {str(r): {"C": ("p1" if "%" in (RE[f"C{r}"].number_format or "") else "n0")} for r in range(4, RE.max_row + 1) if isinstance(RE[f"C{r}"].value, (int, float))}}}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["build_id", "@Sens!D2"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價與折現率的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!J3"],
     "rows": [[il(k), iv(k, f), f"@In!G{IN[k]}|tag", nourl("In", f"J{IN[k]}")] for k, f in (("px", "n2"), ("rf", "p2"), ("b_own", "n2"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A3", "@Risk!B3", "@Risk!C3", "@Risk!D3"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(4, RK.max_row + 1)]},
    {"type": "note", "parts": ["@README!A9"]},
    {"type": "note", "parts": ["@README!A10"]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未取得」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：標為「未取得」的項目", "sheets": {"In": ["B", "J"], "Hist": ["A", "C"], "Comp": ["A", "F", "K"], "對帳": ["A", "C", "I"]}, "empty": "沒有標為未取得的項目。"}]}

cfg = {"company": "貝斯特（Wuxi Best）", "ticker": "300580.SZ", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A2",
       "question": "貝斯特的營收約四分之三來自渦輪增壓器零部件，人形絲杠仍在樣品階段；現價由本業支撐得住嗎，人形絲杠要多大才改變評等",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：傳統汽車零部件年增較高、毛利率回升、人形線模型高需求與較高絲杠份額）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（保守：傳統汽車零部件年減、毛利率回吐、人形線模型低需求）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
