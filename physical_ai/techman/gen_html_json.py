# 由達明機器人成品 xlsx 產生 physical_ai/techman/html.json（個股 HTML 版面規格 v1.3；列號依標籤找，勿手改 html.json）。
# 用法：python3 physical_ai/techman/gen_html_json.py [成品 xlsx] → physical_ai/techman/html.json
# 台股模型對外不公開目標價：本頁不引用任何目標價儲存格（Val／DCF 的每股價值、股權價值、DCF／Comparable／情境／加權目標價、升降級價格，
#   Sens 的加權目標價與 DCF 目標價欄，Recon 反解的驗證說明欄，README 含目標價的列），也不列賣方目標價；只列投資建議、上檔空間與相對基準百分比。建置時以 FORBID 檢查。
# 設定檔文字不得含手寫數字（年度除外）：數字一律用儲存格參照。
import glob, json, os, re, sys
import openpyxl
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl

HERE = os.path.dirname(os.path.abspath(__file__))
X = sys.argv[1] if len(sys.argv) > 1 else sorted(f for f in glob.glob(os.path.join(HERE, "dist", "*.xlsx")))[-1]
wb = openpyxl.load_workbook(X, data_only=True)
V, PL, S, RC, IN, TH, H, RD, D, DZ = (wb[n] for n in ("Val", "PL", "Sens", "Recon", "In", "Thesis", "Hist", "README", "DCF", "對帳"))


def find(ws, label, start=1, col=1, exact=True):
    for r in range(start, ws.max_row + 1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and (v == label if exact else v.startswith(label)):
            return r
    raise KeyError(f"{ws.title} 找不到「{label}」")


VX = {k: find(V, l, exact=False) for k, l in dict(
    px="現價（元）", pxd="股價基準日", ke="股權成本", kdat="稅後債務成本", wacc="加權平均資金成本", ronic="新投資報酬率", g="永續成長率", w="情境權重",
    pv="明確期 FCFF 現值合計", pvtv="終值現值", ev="企業價值 EV", fin="＋金融資產 × 計入比例", stub="＋Stub", tvsh="終值現值占 EV", flag="標示：EV", finsh="金融資產占股權價值",
    c_ni="核心稅後營業利益 FY2028", c_rev="營收 FY2028", up="上檔空間（加權目標價", rate="估值評等", gate="收支關卡（FY2026", gateB="入不敷出判定用", rec="投資建議", dist="距最近級距邊界",
    a_dcf="上檔空間歸因：DCF", a_cu="上檔空間歸因：未調整", a_rel="上檔空間歸因：相對倍數", finps="每股金融資產", finpx="金融資產 ÷ 市值", ev_now="現價隱含核心 EV（市值", evs_now="現價隱含核心 EV ÷ FY2027 營收",
    evs_rel="現價隱含倍數 ÷ 越疆倍數", pe_now="現價 ÷ FY2027 EPS", pe_core="現價隱含核心 EV ÷ FY2027 核心", pai="實體 AI 相關營收占比", newsh="新品（命題二）占 FY2030 營收", om="FY2032 營業利益率", cagr="營收年複合成長").items()}
VX["gatej"] = find(V, "入不敷出判定")
v = lambda k, f="", col="C": f"@Val!{col}{VX[k]}" + (f"|{f}" if f else "")
vl = lambda k: f"@Val!A{VX[k]}"

PB0, PA0, PC0 = (find(PL, f"情境 {s}", exact=False) for s in "BAC")
PLAB = dict(hdr="項目", inst="全球協作機器人裝機（線 2a；台）", k="每台全球協作裝機對應的達明手臂營收（元／台）", armc="商品銷售：協作手臂（既有產品，命題）", hship="全球人形機器人出貨（線 2b；台）",
            hpx="人形每台售價（線 2b；美元）", hsh="達明占全球人形出貨的台數份額", newp="商品銷售：雙臂與輪式人形新品（命題）", arm="商品銷售（機器人手臂） 營收", sol="自動化整合方案 營收", oth="其他 營收",
            rev="營收（合併）", chk1="檢查：產品線合計 − 合併營收（應為 0）", chk2="檢查：子列合計 − 商品銷售（應為 0）", yoy="營收年增率", cogs="營業成本", gp="毛利", gm="毛利率",
            opex="營業費用（推銷＋管理＋研發）", opexr="營業費用率", op="營業利益", opm="營業利益率", int="　其中：利息收入", nonop="業外收支淨額（其他收入）", pt="稅前利益", taxr="有效稅率", tax="所得稅",
            ni="稅後淨利", nim="淨利率", niy="淨利年增率", eps="EPS（元；FY2026 起為稀釋股數）", da="折舊攤銷（扣除租賃本金償還）", cx="資本支出（含無形資產）", dwc="營運資金增加",
            nopat="NOPAT（＝營業利益 ×（1 − 有效稅率））", fcff="FCFF（＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加）", div="現金股利發放",
            fcfe="股東自由現金流扣股利（＝稅後淨利＋折舊攤銷 − 資本支出 − 營運資金增加 − 股利）", fin="期末金融資產", newsh="新品（命題二）營收 ÷ 合併營收")
P = {s: {k: find(PL, l, s0) for k, l in PLAB.items()} for s, s0 in (("B", PB0), ("A", PA0), ("C", PC0))}
PB = P["B"]
rng = lambda ws, r, a="C", b="L": f"@{ws}!{a}{r}:{b}{r}"
inr = {IN.cell(r, 1).value: r for r in range(4, IN.max_row + 1) if IN.cell(r, 1).value}
SCN0 = find(IN, "情境驅動對照", exact=False)
iv = lambda k, f="": f"@In!E{inr[k]}" + (f"|{f}" if f else "")
il = lambda k: f"@In!B{inr[k]}"
SE0 = find(S, "基準（本檔）")
case_rows = [r for r in range(SE0 + 1, S.max_row + 1) if isinstance(S.cell(r, 5).value, (int, float))]
srow = lambda name: find(S, name, SE0)
se = lambda name, f="sp1": f"@Sens!E{srow(name)}|{f}"
RV0 = find(RC, "主導變數")
RCx = {k: find(RC, l, exact=False) for k, l in dict(g26="FY2026 營收年增", q4="4Q26 營收年增", gm="毛利率（基準）", cagr="全球協作裝機 2026–2032", rcagr="營收年複合成長 FY2026–FY2032", om="OMRON 集團占營收",
                                                     evs="現價隱含核心 EV ÷ FY2027 營收", dk="FY2025→FY2026E", nf1="市場共識目標價與共識 EPS：未找到", nf2="達明年出貨台數").items()}
hr = {k: find(H, l, col=2) for k, l in dict(rev="營業收入", arm="商品銷售（機器人手臂）", sol="自動化整合方案", oth="其他").items()}
hchk = find(H, "檢查：產品線合計 − 營業收入", exact=False)
SCN = [{"key": "A", "name": "情境 A（樂觀）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（保守）"}]


def nourl(sh, coord, f=""):
    val = wb[sh][coord].value
    return "（出處含網址，見 xlsx）" if isinstance(val, str) and "http" in val else f"@{sh}!{coord}" + (f"|{f}" if f else "")


def fm(k):
    u = IN.cell(inr[k], 3).value
    return "p2" if u in ("%", "pt", "%/年") else ("yr" if u == "日期" else "n2")


def inrows(keys):
    return [[il(k), f"@In!D{inr[k]}|{fm(k)}", f"@In!E{inr[k]}|{fm(k)}", f"@In!F{inr[k]}|{fm(k)}", f"@In!G{inr[k]}|tag"] for k in keys]


def in_block(title, keys):
    rk = [k for k in keys if IN.cell(inr[k], 4).value is not None or IN.cell(inr[k], 6).value is not None]
    fix = [k for k in keys if k not in rk]
    out = [{"type": "h3", "text": title}]
    if rk: out.append({"type": "table", "head": ["參數", "敏感度低", "基準", "敏感度高", "標記"], "rows": inrows(rk)})
    if fix: out.append({"type": "table", "collapse": True, "summary": f"展開：{title}的固定輸入與情境專屬輸入", "head": ["參數", "敏感度低", "基準", "敏感度高", "標記"], "rows": inrows(fix)})
    return out


GROUPS = [("一、協作手臂與新品（命題模組）", ["grow_q4", "opexq_adj", "dk_A", "dk_B", "dk_C", "omron_sh", "omron_loss", "hshare_A", "hshare_B", "hshare_C", "hramp_fy27", "hramp_fy28", "hramp_fy29",
                                      "gsol_A", "gsol_B", "gsol_C", "goth", "fx_usd"]),
          ("二、損益：毛利率、營業費用、業外與稅", ["gm_base", "gmadj_A", "gmadj_B", "gmadj_C", "elas_A", "elas_B", "elas_C", "int_yield", "oth_nonop", "tax_r", "tax_lt", "payout"]),
          ("三、全公司：股數、折現率、現金流與估值規則", ["px", "px_date", "tp_date", "val_yrs", "hold_yrs", "sh_issued", "sh_esop", "sh_dil", "sh_v", "rf", "erp", "crp", "blume_a", "beta_own", "beta_peer", "beta", "kd",
                                         "wacc_adj", "g_cap", "g_tv", "ronic_sp", "fin_v", "fin_k", "debt_v", "fc_da", "fc_cx", "fc_wc", "t_tgt", "dps_tgt",
                                         "pe_fanuc", "pe_yask", "pe_hiwin", "pe_inov", "pe_estun", "pe_peer", "evs_dobot", "evs_doosan", "evs_peer", "w_evs", "rel_k", "dcf_w", "w_A", "w_B", "w_C", "evs_ttm", "evs_fy"])]
allk = [k for _, ks in GROUPS for k in ks]
missing = [k for k, r in inr.items() if re.fullmatch(r"[A-Za-z][A-Za-z0-9_]*", str(k)) and r < SCN0 and k not in allk]
assert not missing and len(allk) == len(set(allk)), (missing, [k for k in allk if allk.count(k) > 1])

cfg = {
    "company": "達明機器人 Techman Robot", "ticker": "4585.TW", "layout": "v1.3", "wide_text": True,
    "thesis": "@README!A6",
    "question": "協作手臂能否維持高於產業的成長並把偏低的營業利益率拉高；雙臂與輪式人形新品能否成為第二條營收；扣掉上市募得的金融資產後，現價對核心業務的評價是否合理",
    "scenarios": SCN,
    "hero": {"rec": v("rec"),
             "tiles": [["上檔空間（加權，持有期間）", v("up", "sp1"), ["估值評等 ", v("rate")]],
                       [["現價（", v("pxd"), " 收盤）"], v("px", "n2"), "Yahoo Finance 日線"],
                       ["收支關卡（情境 B，FY2026–FY2030）", v("gateB", "n0"), ["百萬元，", v("gatej")]]],
             "note": ["上檔空間 ", v("up", "sp1"), "，估值評等", v("rate"), "，距最近級距邊界 ", v("dist", "n1"), " 個百分點。金融資產占市值 ", v("finpx", "p0"),
                      "；核心業務以同業本益比與協作同業營收倍數各半評價，兩法結果相差數倍，結論對權重敏感。上市僅一年多、公司未提供財測，新品份額為假設。台股模型網站不公開目標價。"]},
    "sections": [],
}

thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "產品線營收（新台幣百萬元，情境 B 堆疊）與營業利益率（右軸，三情境）", "x": rng("PL", PB["hdr"], "F"), "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.25,
     "total": rng("PL", PB["rev"], "F"),
     "bars": [{"name": [f"@PL!A{PB[k]}"], "y": rng("PL", PB[k], "F"), "color": c} for k, c in (("armc", "#0b7a80"), ("newp", "#c29a2b"), ("sol", "#6fc7cb"), ("oth", "#8a8c8c"))],
     "lines": [{"name": ["情境 A：", f"@PL!A{P['A']['opm']}"], "y": rng("PL", P["A"]["opm"], "F"), "axis": "r", "color": "#6f6bae", "dash": True},
               {"name": ["情境 B：", f"@PL!A{PB['opm']}"], "y": rng("PL", PB["opm"], "F"), "axis": "r", "color": "#3b3838", "labels": True},
               {"name": ["情境 C：", f"@PL!A{P['C']['opm']}"], "y": rng("PL", P["C"]["opm"], "F"), "axis": "r", "color": "#b4472f", "dash": True}],
     "caption": "長條＝情境 B 的產品線營收（協作手臂既有產品、雙臂與輪式人形新品、自動化整合方案、其他；合計取合併營收列）；折線＝三情境營業利益率（右軸）。新品營收為假設推算，非獨立證據。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": ["@README!A7", "@README!A8", "@README!A9"]},
    {"type": "list", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "items": ["@README!A10", "@README!A11", "@README!A12"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值評等", v("rate"), "：上檔空間 ", v("up", "sp1"), "，距最近級距邊界 ", v("dist", "n1"), " 個百分點；現金流折現貢獻 ", v("a_dcf", "sp1"), "、同業比較貢獻 ", v("a_cu", "sp1"), "。"],
        ["金融資產是價值的大宗：每股金融資產 ", v("finps", "n1"), " 元，占市值 ", v("finpx", "p0"), "；現價隱含的核心業務企業價值是 FY2027 營收的 ", v("evs_now", "n1"), " 倍（越疆 ", iv("evs_dobot", "n1"),
         " 倍）、FY2027 核心稅後營業利益的 ", v("pe_core", "n0"), " 倍。"],
        ["利益率能否擴張取決於營業費用彈性：情境 B 的 FY2032 營業利益率 ", v("om", "p1", "D"), "（情境 A ", v("om", "p1", "C"), "、情境 C ", v("om", "p1", "E"), "）；彈性取低值時加權目標價相對基準 ",
         se("營業費用彈性（情境 B）（低）"), "，取高值 ", se("營業費用彈性（情境 B）（高）"), "。"],
        ["新品是假設而非實績：情境 B 的新品 FY2030 占營收 ", v("newsh", "p1", "D"), "（情境 A ", v("newsh", "p1", "C"), "）；新品命題歸零時加權目標價相對基準 ", se("新品命題歸零"), "。"],
        ["評價方法的分歧最大：核心業務只用本益比法時相對基準 ", se("營收倍數法權重（低）"), "，只用營收倍數法 ", se("營收倍數法權重（高）"), "；協作同業倍數取高值（兩家幾何平均）時 ",
         se("協作同業企業價值對營收倍數（高）"), "。"]]},
    {"type": "h3", "text": "失效條件與風險登錄"},
    {"type": "list", "items": ["@README!A13", "@README!A14", "@README!A15"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "compare", "title": "現價隱含的核心業務倍數與本模型上檔空間歸因（台股模型網站不公開本檔目標價，也不列賣方目標價；現價見頁首橫幅）",
     "groups": [{"name": "核心業務企業價值 ÷ FY2027 營收（倍）", "fmt": "n2", "items": [{"name": "達明（現價隱含，扣除金融資產）", "v": v("evs_now")},
                                                                       {"name": [il("evs_dobot")], "v": iv("evs_dobot"), "ref": True}]},
                {"name": "本模型：上檔空間與歸因", "fmt": "sp1", "items": [{"name": "加權上檔空間", "v": v("up")}, {"name": "現金流折現貢獻", "v": v("a_dcf")}, {"name": "同業比較貢獻", "v": v("a_cu")}]}],
     "caption": "左組：以現價扣除金融資產後的核心業務企業價值，對 FY2027 營收的倍數，與協作純同業越疆並列（灰色＝同業）。右組：加權上檔空間，及現金流折現與同業比較兩段貢獻（相對倍數未調整，合計等於上檔空間）。"},
    {"type": "note", "parts": ["現金流折現與同業比較各占一半，三情境權重 ", v("w", "p0", "C"), "／", v("w", "p0", "D"), "／", v("w", "p0", "E"),
                               "；投資建議依加權上檔空間的五級規則判定，並經收支關卡檢查。同業比較把核心業務與金融資產分開：核心業務以有獲利工業機器人同業的前瞻本益比、與協作純同業的企業價值對營收倍數兩法加權，金融資產以帳面計。",
                               "市場共識目標價：未找到（本頁亦不列賣方目標價）。"]},
    {"type": "table", "head": ["項目", "值"], "rows": [
        [vl("up"), v("up", "sp1")], [vl("rate"), v("rate")], [vl("rec"), v("rec")], [vl("dist"), v("dist", "n1")], [vl("gatej"), v("gatej")],
        [vl("finps"), v("finps", "n1")], [vl("finpx"), v("finpx", "p1")], [vl("ev_now"), v("ev_now", "n0")], [vl("evs_now"), v("evs_now", "n2")], [vl("evs_rel"), v("evs_rel", "n2")],
        [vl("pe_now"), v("pe_now", "n1")], [vl("pe_core"), v("pe_core", "n1")], [vl("pai"), v("pai", "p0")]]},
    {"type": "h3", "text": "折現率"},
    {"type": "table", "head": ["項目", "值"], "rows": [[vl(k), v(k, "p2")] for k in ("wacc", "ke", "kdat", "ronic", "g")]},
    {"type": "h3", "text": "現金流折現彙總（新台幣百萬元）"},
    {"type": "table", "grid": True, "head": ["項目", "情境 A", "情境 B", "情境 C"], "rows": [
        [vl(k), f"@Val!C{VX[k]}:E{VX[k]}|{f}"] for k, f in (("pv", "n0"), ("pvtv", "n0"), ("ev", "n0"), ("fin", "n0"), ("tvsh", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：其他調整項、標示與情境權重", "grid": True, "head": ["項目", "情境 A", "情境 B", "情境 C"], "rows": [
        [vl(k), f"@Val!C{VX[k]}:E{VX[k]}|{f}"] for k, f in (("stub", "n0"), ("flag", ""), ("w", "p0"), ("gate", "n0"), ("cagr", "p1"), ("om", "p1"), ("newsh", "p1"))]},
    {"type": "h3", "text": "同業比較（FY2028；核心業務兩法）"},
    {"type": "table", "grid": True, "head": ["項目", "情境 A", "情境 B", "情境 C"], "rows": [
        [vl("c_ni"), f"@Val!C{VX['c_ni']}:E{VX['c_ni']}|n0"], [vl("c_rev"), f"@Val!C{VX['c_rev']}:E{VX['c_rev']}|n0"],
        [il("pe_peer"), iv("pe_peer", "n2"), "", ""], [il("evs_peer"), iv("evs_peer", "n2"), "", ""], [il("w_evs"), iv("w_evs", "p0"), "", ""], [il("rel_k"), iv("rel_k", "n2"), "", ""]]},
    {"type": "table", "collapse": True, "summary": "展開：同業倍數明細與出處", "head": ["同業", "倍數", "標記", "出處", "說明"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr[k]}|tag", nourl("In", f"H{inr[k]}"), nourl("In", f"J{inr[k]}")] for k in ("pe_fanuc", "pe_yask", "pe_hiwin", "pe_inov", "pe_estun", "pe_peer", "evs_dobot", "evs_doosan", "evs_peer")]},
    {"type": "table", "collapse": True, "summary": "展開：上檔空間歸因與評等規則", "head": ["項目", "值"], "rows": [
        [vl(k), v(k, "sp1")] for k in ("a_dcf", "a_cu", "a_rel")] + [[vl("rate"), f"@Val!G{VX['rate']}"], [vl("rec"), f"@Val!G{VX['rec']}"]]},
]}

# ---- 敏感度（加權目標價相對基準 %；不引用 Sens 的目標價欄）----
lo = [r for r in case_rows if str(S.cell(r, 1).value).endswith("（低）")]
hi = [r for r in case_rows if str(S.cell(r, 1).value).endswith("（高）")]
oth = [r for r in case_rows if r not in lo + hi and abs(S.cell(r, 5).value) > 0]
TOR = {"type": "tornado", "sheet": "Sens", "label_col": "A", "value_col": "E", "fmt": "sp1"}
big = lambda rs: [r for r in rs if abs(S.cell(r, 5).value) >= 0.1]
small = lambda rs: [r for r in rs if 0 < abs(S.cell(r, 5).value) < 0.1]
j = lambda rs: ",".join(map(str, rs))
def main_tor(side, rs):
    if big(rs): return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，變動達兩位數百分比的案例", rows=j(big(rs)))
    return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（沒有變動達兩位數百分比的案例；列出影響最大者）", rows=j(sorted(rs, key=lambda r: -abs(S.cell(r, 5).value))[:1]))
sens_blocks = [main_tor("低", lo), main_tor("高", hi),
               {"type": "note", "parts": ["敏感度為整本重算快照：一次只改一個輸入（或一組情境權重），其他不變，讀加權目標價相對基準的變動。金融資產收益率與其他業外只影響淨利與收支關卡，不影響估值。"]}]
if big(oth): sens_blocks.append(dict(TOR, title="加權目標價相對基準：情境權重與整組案例，變動達兩位數百分比者", rows=j(big(oth))))
shown = set(map(int, (main_tor("低", lo)["rows"] + "," + main_tor("高", hi)["rows"]).split(",")))
for nm, rs in (("輸入取低值", lo), ("輸入取高值", hi), ("情境權重與整組案例", oth)):
    rest = [r for r in small(rs) if r not in shown]
    if rest: sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：{nm}，其餘案例", rows=j(rest), collapse=True, summary=f"展開：{nm}，變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（相對基準、現金流折現相對基準與估值評等）", "head": ["驅動", "加權目標價相對基準", "現金流折現相對基準", "估值評等", "讀法"],
                    "rowgen": {"sheet": "Sens", "rows": j(case_rows), "cols": ["A", "E", "G", "H", "I"], "fmts": ["", "sp1", "sp1", "", ""]}})
sens_blocks.append({"type": "kv", "items": [["模型狀態", f"@Sens!D{find(S, '模型狀態')}"], ["建置識別碼", f"@Sens!D{find(S, 'build_id')}"]]})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼", "blocks": [
    {"type": "note", "parts": ["本模型未建反向現金流折現頁，以整本重算反解代替：一次只動情境 B 的一個主導變數（情境 A、C 不動），求加權目標價等於現價、以及落在升一級與降一級邊界所需的值。「搜尋範圍內無解」表示只動這個變數到不了該門檻。"]},
    {"type": "table", "head": [f"@Recon!{c}{RV0}" for c in "ABCDE"],
     "rows": [[f"@Recon!A{r}"] + [f"@Recon!{c}{r}|{f}" for c in "BCDE"] for r, f in ((RV0 + 1, "sp1"), (RV0 + 2, "n1"), (RV0 + 3, "n2"))]},
    {"type": "table", "head": ["對照", "值"], "rows": [
        ["情境 B 現行假設：份額乘單價年變化", iv("dk_B", "sp1")], ["情境 B 現行假設：人形與雙臂新品台數份額", iv("hshare_B", "p2")], ["情境 B 現行假設：營業費用彈性", iv("elas_B", "n2")],
        [vl("evs_now"), v("evs_now", "n2")], [vl("pe_core"), v("pe_core", "n1")]]}]}

# ---- 損益（標準損益表；IFRS）----
STD = [("rev", "n0"), ("yoy", "p1"), ("cogs", "n0"), ("gp", "n0"), ("gm", "p1"), ("opex", "n0"), ("op", "n0"), ("opm", "p1"), ("nonop", "n0"), ("pt", "n0"), ("tax", "n0"), ("ni", "n0"), ("nim", "p1"), ("eps", "n2"), ("niy", "p1")]
pl_sec = {"id": "pl", "title": "損益", "blocks": [
    {"type": "theme", "title": "合併營收（新台幣百萬元，三情境並列）與營業利益率（右軸，情境 B）", "x": rng("PL", PB["hdr"]), "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：", f"@PL!A{P[s]['rev']}"], "y": rng("PL", P[s]["rev"]), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": ["情境 B：", f"@PL!A{PB['opm']}"], "y": rng("PL", PB["opm"]), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 營業利益率（右軸）。FY2023–FY2025 為實績、FY2026 為前三季實績加第四季模型，三情境自 FY2027 起分化。"},
    {"type": "note", "parts": ["口徑：GAAP（國際財務報導準則 IFRS，台灣上市公司法定財報口徑；公司與市場皆用此口徑，未做 Non-GAAP 調整）。歷史三年取財報，預測取情境 B；FY2023 為資料商轉錄。公司沒有非控制權益；業外主要是上市募得資金的利息收入。"]},
    {"type": "table", "grid": True, "caption": "標準損益表（情境 B；新台幣百萬元，EPS 為元；GAAP／IFRS）", "head": ["項目", rng("PL", PB["hdr"])],
     "rows": [[f"@PL!A{PB[k]}", rng("PL", PB[k]) + f"|{f}"] for k, f in STD]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（情境 A／B／C 並列，含折線）", "years": rng("PL", PB["hdr"], "F"), "metrics": [
        {"name": "合併營收（新台幣百萬元）", "fmt": "n0", "chart": True, "rows": {s: rng("PL", P[s]["rev"], "F") for s in "ABC"}},
        {"name": "營業利益率", "fmt": "p1", "chart": True, "rows": {s: rng("PL", P[s]["opm"], "F") for s in "ABC"}},
        {"name": "EPS（元）", "fmt": "n2", "chart": True, "rows": {s: rng("PL", P[s]["eps"], "F") for s in "ABC"}}]},
    {"type": "table", "grid": True, "collapse": True, "summary": "展開：費用率、稅率、現金流與收支關卡（情境 B）", "head": ["項目", rng("PL", PB["hdr"])],
     "rows": [[f"@PL!A{PB[k]}", rng("PL", PB[k]) + f"|{f}"] for k, f in (("opexr", "p1"), ("int", "n0"), ("taxr", "p1"), ("da", "n0"), ("cx", "n0"), ("dwc", "n0"), ("nopat", "n0"), ("fcff", "n0"), ("div", "n0"), ("fcfe", "n0"), ("fin", "n0"))]}]}

# ---- 驅動因子：產品線營收推導 ----
TR = {k: find(TH, l, exact=False) for k, l in dict(k25="FY2025 實績：商品銷售", k26="FY2026E：錨點手臂營收", dk26="FY2025→FY2026E 變化", cagr="線 2a 基準：全球協作裝機").items()}
th_rows = [r for r in range(4, TR["k25"] - 1) if TH.cell(r, 1).value]
drivers = {"id": "drivers", "title": "驅動因子 → 推導量", "blocks": [
    {"type": "theme", "title": "商品銷售（機器人手臂）營收（新台幣百萬元，情境 B 堆疊）與全球協作機器人裝機（右軸，台）", "x": rng("PL", PB["hdr"], "F"), "fmt": "n0", "fmt_r": "n0", "stack": True, "pad": 1.25,
     "total": rng("PL", PB["arm"], "F"),
     "bars": [{"name": [f"@PL!A{PB[k]}"], "y": rng("PL", PB[k], "F"), "color": c} for k, c in (("armc", "#0b7a80"), ("newp", "#c29a2b"))],
     "lines": [{"name": [f"@PL!A{PB['inst']}"], "y": rng("PL", PB["inst"], "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "協作手臂（既有產品）＝全球協作機器人裝機（工業機器人線模型，基準）× 每台全球裝機對應的達明手臂營收；新品＝全球人形出貨（人形機器人線模型）× 達明台數份額 × 每台售價 × 匯率。兩條子列合計等於商品銷售（機器人手臂）。"},
    {"type": "h3", "text": "產品線營收推導（情境 B）"},
    {"type": "table", "grid": True, "head": ["項目", rng("PL", PB["hdr"])], "rows": [[f"@PL!A{PB[k]}", rng("PL", PB[k]) + f"|{f}"] for k, f in (
        ("inst", "n0"), ("k", "n0"), ("armc", "n0"), ("hship", "n0"), ("hpx", "n0"), ("hsh", "p2"), ("newp", "n0"), ("arm", "n0"), ("sol", "n0"), ("oth", "n0"), ("rev", "n0"), ("chk1", "n2"), ("chk2", "n2"), ("yoy", "p1"), ("newsh", "p1"))]},
    {"type": "table", "grid": True, "caption": "情境驅動（三情境並排，進加權目標價）", "head": [f"@In!B{SCN0 + 1}", f"@In!C{SCN0 + 1}", f"@In!D{SCN0 + 1}:F{SCN0 + 1}"],
     "rows": [[f"@In!B{r}", f"@In!C{r}", f"@In!D{r}:F{r}|" + ("n2" if IN.cell(r, 3).value == "x" and IN.cell(r, 1).value != "scn_w" else "p2")] for r in range(SCN0 + 2, SCN0 + 8)]},
    {"type": "table", "collapse": True, "summary": "展開：線模型取數（工業機器人線與人形機器人線的下游取數；情境 A 讀高、情境 B 讀基準、情境 C 讀低）", "grid": True, "head": ["@Thesis!A3", "@Thesis!B3", "@Thesis!C3:J3", "@Thesis!K3", "@Thesis!M3"],
     "rows": [[f"@Thesis!A{r}", f"@Thesis!B{r}", f"@Thesis!C{r}:J{r}|n0", f"@Thesis!K{r}|tag", f"@Thesis!M{r}"] for r in th_rows]},
    {"type": "table", "caption": "每台全球協作裝機對應的達明手臂營收（份額乘單價的合成量）", "head": ["項目", "值"], "rows": [
        [f"@Thesis!A{TR['k25']}", f"@Thesis!C{TR['k25']}|n0"], [f"@Thesis!A{TR['k26']}", f"@Thesis!D{TR['k26']}|n0"], [f"@Thesis!A{TR['dk26']}", f"@Thesis!D{TR['dk26']}|sp1"], [f"@Thesis!A{TR['cagr']}", f"@Thesis!D{TR['cagr']}|p1"]]},
] + [b for t, ks in GROUPS for b in in_block(t, ks)]}

dz_rows = [r for r in range(4, DZ.max_row + 1) if DZ.cell(r, 1).value and not str(DZ.cell(r, 1).value).startswith("實體 AI 分部占估值")]   # 該列與每股金融資產合看可反推每股價值
recon = {"id": "recon", "title": "對帳", "blocks": [
    {"type": "note", "parts": ["@Recon!A1"]},
    {"type": "table", "head": ["項目", "模型值", "對照值", "差", "標記", "說明"], "rows": [
        [f"@Recon!A{RCx[k]}", f"@Recon!B{RCx[k]}|{f}", f"@Recon!C{RCx[k]}|{f}", f"@Recon!D{RCx[k]}|{fd}", f"@Recon!E{RCx[k]}|tag", f"@Recon!G{RCx[k]}"]
        for k, f, fd in (("g26", "p1", "sp1"), ("q4", "p1", "sp1"), ("gm", "p1", "sp1"), ("cagr", "p1", "sp1"), ("rcagr", "p1", "sp1"), ("om", "p1", "sp1"), ("evs", "n2", "n2"), ("dk", "sp1", "sp1"))]},
    {"type": "list", "items": [f"@Recon!A{RCx['nf1']}", f"@Recon!A{RCx['nf2']}"]},
    {"type": "table", "grid": True, "caption": "產品線營收與合併營收對帳（財報與年報原文；新台幣百萬元；核對列應為零）", "head": ["@Hist!B3", "@Hist!D3:I3"],
     "rows": [[f"@Hist!B{hr[k]}", f"@Hist!D{hr[k]}:I{hr[k]}|n1"] for k in ("arm", "sol", "oth", "rev")] + [[f"@Hist!A{hchk}", f"@Hist!D{hchk}:I{hchk}|n2"]]},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳與不一致處（對帳頁）", "head": ["@對帳!A3:E3", "@對帳!G3:H3"], "rows": [[f"@對帳!A{r}:E{r}", f"@對帳!G{r}:H{r}"] for r in dz_rows]}]}

status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["版本", "$version"], ["成品", "$xlsx"], ["雜湊指紋", "$sha"], ["模型標題", "@README!A1"], ["股價基準日", v("pxd")], ["建置識別碼", f"@Sens!D{find(S, 'build_id')}"]]},
    {"type": "list", "items": ["@README!A16", "@README!A17", f"@README!A{RD.max_row}"]},
    {"type": "scan", "needle": "未找到", "sheets": {"Hist": ["M"], "In": ["J"], "Recon": ["A"]}, "collapse": True, "summary": "展開：標「未找到」的項目"},
    {"type": "note", "parts": ["來源清單（含網址）與每個輸入的出處、來源誘因見 xlsx 的 Sources 頁與 In 頁來源欄；本頁為自含頁面，不放外部網址。"]}]}

cfg["sections"] = [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]

# ---- 不得引用目標價儲存格 ----
FORBID = set()
for lab in ("每股價值（評價日）", "DCF 情境價值推到 12 個月後", "終值替代法的每股價值", "DCF 目標價（情境加權）", "股權價值", "Comparable 股權價值", "核心價值：本益比法", "核心價值：EV ÷ 營收法", "核心價值（兩法加權）",
            "Comparable（未調整，每股）", "Comparable（相對倍數調整後", "Comparable 目標價", "顯示用：只用本益比法", "顯示用：只用 EV ÷ 營收法", "情境目標價", "加權目標價（元）", "終值替代法下的加權目標價",
            "目標價達此值即升一級", "目標價低於此值即降一級"):
    FORBID |= {f"Val!{c}{find(V, lab, exact=False)}" for c in "CDEF"}
FORBID |= {f"Val!{c}{VX['finsh']}" for c in "CDEF"}   # 金融資產占股權價值：與每股金融資產合看可反推每股價值
FORBID |= {f"Sens!{c}{r}" for c in "DF" for r in range(SE0, S.max_row + 1)} | {"Sens!D6"}
FORBID |= {f"Recon!F{r}" for r in range(RV0 + 1, RV0 + 4)}
FORBID |= {f"README!A{r}" for r in range(1, RD.max_row + 1) if re.search(r"目標價 \d|DCF \d|Comparable \d|達 \d|低於 \d|本益比法 \d|營收倍數法 \d", str(RD.cell(r, 1).value))}
FORBID |= {f"DCF!{c}{r}" for c in "BCDEFG" for r in range(1, D.max_row + 1) if any(t in str(D.cell(r, 1).value or "") for t in ("股權價值", "每股價值", "推到 12 個月後"))}
txt = json.dumps(cfg, ensure_ascii=False)
refs = set()
for m in re.finditer(r'"@([^"|]+)', txt):
    for part in m.group(1).split(","):
        sh, _, co = part.partition("!")
        if ":" in co:
            a, b = co.split(":")
            ca, ra = re.match(r"([A-Z]+)(\d+)", a).groups(); cb, rb = re.match(r"([A-Z]+)(\d+)", b).groups()
            for rr in range(int(ra), int(rb) + 1):
                for cc in range(ci(ca), ci(cb) + 1): refs.add(f"{sh}!{gl(cc)}{rr}")
        else:
            refs.add(f"{sh}!{co}")
bad = sorted(refs & FORBID)
assert not bad, f"html.json 引用了目標價儲存格：{bad}"
OUT = os.path.join(HERE, "html.json")
json.dump(cfg, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(f"html.json：{len(cfg['sections'])} 章；引用 {len(refs)} 格；目標價儲存格 0 格")
