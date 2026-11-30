# 產生 physical_ai/teco/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 台股模型對外不公開目標價：本頁不引用任何目標價儲存格（Val 的 DCF／Comparable／情境／加權目標價、翻轉價、隱含本益比、市場共識目標價，
# DCF 頁股權價值、每股價值與推到目標時點的價值，Sens 的目標價欄與快照基準值，Recon 的目標價對照列，In 頁分析師目標價，README 含目標價的列），
# 也不放賣方目標價；結尾以 FORBID 檢查。結構沿用 physical_ai/bizlink/gen_html_json.py。
# 用法：python3 physical_ai/teco/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/teco/html.json
import glob, json, os, re, sys
import openpyxl
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl

HERE = os.path.dirname(os.path.abspath(__file__))
X = sys.argv[1] if len(sys.argv) > 1 else sorted(glob.glob(os.path.join(HERE, "dist", "*.xlsx")))[0]
wb = openpyxl.load_workbook(X, data_only=True)
P, V, I, D, SE, RC, H, RD = wb["PL"], wb["Val"], wb["In"], wb["DCF"], wb["Sens"], wb["Recon"], wb["Hist"], wb["README"]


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


LABS = {"me_core": "營收：機電系統事業群：既有業務（子列）", "rob": "營收：機電系統事業群：機器人關節模組（命題子列，增量）", "me": "營收：機電系統事業群（事業群）",
        "pw": "營收：電力能源事業群（事業群）", "ac": "營收：空調科技事業群（事業群）", "es": "營收：能源暨系統自動化事業群（事業群）",
        "oth": "營收：其他與沖銷（合併營收 − 四個事業群）", "rev": "營收（合併）", "chk1": "檢查：分部合計 − 合併營收", "chk2": "檢查：子列合計 − 機電系統事業群",
        "gr": "營收年增率", "cogs": "營業成本", "gp": "毛利", "gm": "毛利率", "opex": "營業費用", "opr": "營業費用率", "op": "營業利益", "opm": "營業利益率",
        "fin": "業外收支淨額（其他收入淨額）", "pbt": "稅前利益", "tax": "所得稅", "ni_all": "稅後淨利（含非控制權益）", "nci": "非控制權益淨利", "ni": "稅後淨利（歸屬母公司）",
        "nim": "淨利率", "sh": "加權平均股數（百萬股）", "eps": "EPS（基本，元）", "nig": "淨利年增率", "da": "折舊與攤銷", "cx": "資本支出", "dwc": "營運資金增加",
        "fcff": "FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加）", "div": "發放現金股利", "fcfad": "自由現金流扣股利（收支關卡用）",
        "fmkt": "參考：線 6 無框力矩馬達市場（百萬美元；五線歸因）", "pai": "實體 AI 相關（機器人關節模組命題子列）占合併營收"}
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = dict(hdr=h + 1, **{k: find(P, t, h) for k, t in LABS.items()})
B = PR["B"]
YC = "CDEFGHIJKL"   # PL：C＝FY2023 … L＝FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VR = {k: find(V, t) for k, t in dict(dcfr="DCF 情境價值推到目標時點", ca="Comparable（相對倍數調整後，進加權）", tps="各情境目標價（DCF 權重 × DCF ＋ 其餘權重 × Comparable）",
                                       tp="加權目標價（元）", dcf="DCF 目標價（情境加權）", cmp="Comparable 目標價（情境加權，進加權）", px="現價（In 頁 px）", up="上檔空間",
                                       rt="估值評等（只看上檔空間）", vg="入不敷出判定用：情境 B 合計", gj="入不敷出判定", rec="投資建議", dist="距最近級距邊界（百分點）",
                                       bnd="翻轉目標價：升一級／降一級", a1="上檔三段歸因：DCF 貢獻", a2="上檔三段歸因：未調整 Comparable 貢獻", a3="上檔三段歸因：相對倍數調整貢獻",
                                       pd2="期間：持有（股價日 → 目標價時點，年）", wk="WACC／ke／g／RONIC", pe="隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS",
                                       pe0="現價 ÷ 情境 B FY2026 EPS", pe1="現價 ÷ 情境 B FY2027 EPS", pec="現價 ÷ 法人 FY2027 EPS 預估區間中點", pb="現價 ÷ 每股淨值",
                                       tvs="DCF 終值占 EV（情境 B）").items()}
for k, t in dict(cu="Comparable（未調整）", cons="市場共識目標價", gate="收支關卡：", pe2="東元現行前瞻 P/E", invs="金融資產與權益法投資", pai="實體 AI 相關（機器人",
                 paiv="實體 AI 相關占估值", mes="機電系統事業群占", pws="電力能源事業群占", pdm="期間：模型折現").items():
    VR[k] = find(V, t, exact=False)
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")

DB = find(D, "情境 B（基準）")
DK = {k: find(D, t) for k, t in dict(ke="ke（股權成本）", e="股權市值 E（新台幣百萬元）", dd="負債 D（有息負債＋租賃負債）", kd="稅後 kd", wacc="WACC",
                                       g="永續成長率 g＝MIN(上限, 無風險利率)＋加減", ronic="RONIC").items()}
DK["nc"] = find(D, "淨現金與投資＝", exact=False)
DT = dict(pvx="明確期現值合計", tv="終值（FY2032 年底）", pvtv="終值現值", ev="企業價值 EV", eq="股權價值", psv="每股價值（評價日）",
          d12="DCF 情境價值推到目標時點（×(1＋ke)^t − 期間股利）", tvsh="終值占 EV", alt="終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到目標時點）",
          stub="＋Stub 期 FCFF（FY2026 FCFF × 年數比例）", ncv="＋淨現金與投資（評價日）")
DBR = {k: find(D, t, DB) for k, t in DT.items()}
DA, DC = find(D, "情境 A（樂觀）"), find(D, "情境 C（保守）")
def dsc(k):
    t = D.cell(DBR[k], 1).value
    return [f"@DCF!B{find(D, t, DA)}", f"@DCF!B{DBR[k]}", f"@DCF!B{find(D, t, DC)}"]

# ---------------- 敏感度（只引用相對基準百分比，不引用目標價欄） ----------------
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
    return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（沒有變動達兩位數百分比的案例；列出影響最大者）",
                rows=",".join(map(str, sorted(rs, key=lambda r: -abs(SE.cell(r, 5).value))[:1])))
sens_blocks = [main_tor("低", lo), main_tor("高", hi),
               {"type": "note", "parts": ["一次動一個輸入（取敏感度低值或高值），整本以 LibreOffice 重算；結果為建置時的常數快照。本頁只列相對基準的百分比與估值評等，不列目標價（台股）。"]},
               {"type": "kv", "items": [["@Sens!A4", "@Sens!D4"]]}]
if oth:
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、終值替代法", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in small(rs) if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True,
                                summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（相對基準與估值評等）",
                    "head": [f"@Sens!{c}{SH}" for c in "ABEGH"],
                    "rowgen": {"sheet": "Sens", "rows": f"{SH + 1}-{s_end}", "cols": ["A", "B", "E", "G", "H"], "fmts": ["", "", "sp1", "sp1", ""]}})
sens_blocks.append({"type": "note", "parts": [f"@Sens!A{SE.max_row}"]})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['up']}", vv("up", "B", "sp1"), ["估值評等 ", vv("rt")]],
                  [il("px"), iv("px", "n2"), ["股價基準日 ", iv("px_date")]],
                  [f"@Val!A{VR['vg']}", vv("vg", "B", "n0"), ["百萬元，收支關卡", vv("gj")]]],
        "note": ["上檔空間 ", vv("up", "B", "sp1"), "，距評等級距邊界 ", vv("dist", "B", "n1"), " 個百分點；只看保守情境時估值評等為", f"@Sens!H{find(SE, '只看情境 C')}",
                 "。評等由機電系統與電力能源兩個事業群、利潤率、折現率與長期投資計入比例決定；機器人關節模組在情境 B 末年只占營收 ", vv("paiv", "B", "p1"),
                 "。台股模型不公開目標價，本頁只列投資建議與上檔空間。"]}

thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "合併營收依事業群堆疊（新台幣百萬元）與機器人關節模組占營收：FY2026–FY2032（情境 B）", "x": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3, "total": pl("rev", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c}
              for k, c in (("me_core", "#0b7a80"), ("rob", "#b4472f"), ("pw", "#6fa8dc"), ("ac", "#c29a2b"), ("es", "#7fb8bb"), ("oth", "#a6a6a6"))],
     "lines": [{"name": [f"@PL!A{B['pai']}"], "y": pl("pai", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝四個事業群（機電系統拆成既有業務與機器人關節模組命題子列）加其他與沖銷，合計等於合併營收；折線＝機器人關節模組占合併營收（右軸）。這是模型輸出，非獨立證據。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：機電系統既有業務 FY2027 年增（情境 B ", iv("grme_fy27_B", "p0"), "）、電力能源 FY2027 年增（", iv("grpw_fy27_B", "p0"), "）、FY2027 毛利率（",
         iv("gm_fy27_B", "p1"), "）、長期投資計入比例（", iv("inv_k", "p0"), "）、同業前瞻本益比中位數（", iv("pe_med", "n1"), " 倍）。"],
        "@README!A7"]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A8"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：上檔空間 ", vv("up", "B", "sp1"), "（DCF 貢獻 ", vv("a1", "B", "sp1"), "、Comparable 貢獻 ", vv("a2", "B", "sp1"), "），投資建議", vv("rec"), "；距評等邊界 ",
         vv("dist", "B", "n1"), " 個百分點，DCF 終值占企業價值 ", vv("tvs", "B", "p0"), "。"],
        ["本益比：現價是模型 FY2026 每股盈餘的 ", vv("pe0", "B", "x1"), "、FY2027 的 ", vv("pe1", "B", "x1"), "，是法人 FY2027 預估區間中點的 ", vv("pec", "B", "x1"),
         "；同業前瞻本益比中位數 ", iv("pe_med", "n1"), " 倍；股價淨值比 ", vv("pb", "B", "x1"), "。"],
        ["財報：最近一季營收 ", "@Hist!F3|n0", " 百萬元、營業利益 ", "@Hist!F7|n0", " 百萬元、每股盈餘 ", "@Hist!F14|n2", " 元；FY2026 機電系統占營收 ", vv("mes", "B", "p0"),
         "、電力能源占 ", vv("pws", "B", "p0"), "。"],
        ["長期投資：金融資產與權益法投資計入後占 DCF 股權價值 ", vv("invs", "B", "p0"), "；持股明細與評價日後市價未取得，計入比例是承重假設。"],
        ["實體 AI：機器人關節模組營收公司未揭露，FY2026 列零；情境 B 末年占估值比重約 ", vv("paiv", "B", "p1"), "，結論不靠機器人。"]]},
    {"type": "h3", "text": "失效條件與範圍"},
    {"type": "note", "parts": ["@README!A6"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "compare", "title": "上檔空間與歸因，以及現價對每股盈餘的倍數（本模型目標價依台股規則不公開；現價見頁首）",
     "groups": [{"name": "上檔空間與歸因", "fmt": "sp1", "items": [{"name": "加權上檔空間", "v": vv("up")}, {"name": "DCF 貢獻", "v": vv("a1")}, {"name": "Comparable 貢獻", "v": vv("a2")}]},
                {"name": "本益比（倍）", "fmt": "n1", "items": [{"name": "現價 ÷ 模型 FY2026 每股盈餘", "v": vv("pe0")}, {"name": "現價 ÷ 模型 FY2027 每股盈餘", "v": vv("pe1")},
                                                         {"name": "現價 ÷ 法人 FY2027 每股盈餘預估區間中點", "v": vv("pec"), "ref": True},
                                                         {"name": "同業前瞻本益比中位數", "v": iv("pe_med"), "ref": True}]}],
     "caption": "左組：加權上檔空間與 DCF、Comparable 兩段貢獻（相對倍數未調整，貢獻為零；兩段合計等於上檔空間）。右組：現價對模型與法人每股盈餘的倍數，灰色為法人與同業（利害關係方或他模型資料）。"},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("px", "n2"), ("up", "sp1"), ("rt", ""), ("vg", "n0"), ("gj", ""), ("rec", ""), ("dist", "n1"))]},
    {"type": "note", "parts": ["@README!A9"]},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "DCF 彙總（新台幣百萬元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n0"), ("pvtv", "n0"), ("ev", "n0"), ("ncv", "n0"), ("tvsh", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：折現率組成、淨現金與投資、股數", "head": ["項目", "數值"],
     "rows": [[il(k), iv(k, f)] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("kd", "p2"), ("sh_v", "n0"), ("cash_v", "n0"), ("debt_v", "n0"),
                                            ("lease_v", "n0"), ("divp_v", "n0"), ("inv_v", "n0"), ("inv_k", "p0"), ("mi_v", "n0"))]
             + [[f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n0"], [f"@DCF!A{DK['dd']}", f"@DCF!B{DK['dd']}|n0"], [f"@DCF!A{DK['nc']}", f"@DCF!B{DK['nc']}|n0"],
                [f"@DCF!A{DBR['stub']}", f"@DCF!B{DBR['stub']}|n0"]]},
    {"type": "table", "caption": "上檔歸因、倍數與多角化比重", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("pd2", "n2"), ("pe0", "x1"), ("pe1", "x1"), ("pec", "x1"), ("pe2", "n2"),
                                                            ("pb", "x2"), ("wk", ""), ("tvs", "p1"), ("invs", "p1"), ("pai", "p1"), ("paiv", "p1"), ("mes", "p1"), ("pws", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：同業前瞻本益比與中位數（分母為各同業在本專案個股模型情境 B 的同期間每股盈餘）", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}")] for k in ("pe_nidec", "pe_rrx", "pe_yask", "pe_inov", "pe_fanuc", "pe_hiwin", "pe_med")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與評等規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"]
              for k, f in (("w_dcf", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n2"), ("t_tgt", "n2"))]}]}

RV0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使上檔空間為零（模型價值等於現價）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。"]},
    {"type": "table", "caption": "反解（整本重算；批次格點加線性內插，常數為建置時結果；參數代號見 xlsx Recon 頁）", "head": [f"@Recon!{c}{RV0}" for c in "ECD"] + [f"@Recon!A{RV0}"],
     "rowgen": {"sheet": "Recon", "rows": f"{RV0 + 1}-{RC.max_row}", "cols": ["E", "C", "D", "A"], "fmts": ["", "n4", "n4", ""]}}]}

STD = list(YC)
STDROWS = ["rev", "gr", "cogs", "gp", "gm", "opex", "opr", "op", "opm", "fin", "pbt", "tax", "ni_all", "nci", "ni", "nim", "sh", "eps", "nig"]
PCT = {"gr", "gm", "opr", "opm", "nim", "nig"}
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "合併營收（新台幣百萬元）× 情境 A／B／C 與營業利益率（情境 B）：FY2024–FY2032", "x": f"@PL!D{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0",
     "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s, "D"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B", "D"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境合併營收；折線＝情境 B 營業利益率（右軸）。FY2024–FY2025 為實績，FY2026 為前三季實績加第四季模型（三情境相同），分化從 FY2027 開始。"},
    {"type": "note", "parts": ["會計口徑：IFRS（台灣上市公司申報口徑，即當地 GAAP）；本模型沒有 Non-GAAP 調整指標，估值的每股盈餘與現金流都用同一口徑。FY2026 業外含第二季金融資產評價利益（非經常），FY2027 起業外回到常態值。"]},
    {"type": "table", "caption": "標準損益表（IFRS；新台幣百萬元，EPS 為元）：FY2023–FY2025 實績、FY2026 前三季實績加第四季模型、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|" + ("p1" if k in PCT else "n2" if k in ("eps",) else "n0") for c in STD] for k in STDROWS]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "合併營收（新台幣百萬元）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（新台幣百萬元）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "毛利率", "fmt": "p1", "rows": {s: pl("gm", s, "F") for s in "ABC"}},
                 {"name": "每股盈餘（元）", "fmt": "n2", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣股利（新台幣百萬元；收支關卡用）", "fmt": "n0", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流（新台幣百萬元）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['fcfad']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n0"] * len(STD[3:])}}]}

def ptab(cap, keys):
    return {"type": "table", "caption": cap, "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
            "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]}

SCNF = [("fmkt_fy27", "n0"), ("fmkt_fy30", "n0"), ("fmkt_fy32", "n0"), ("rshr", "p1"), ("grme_fy27", "p0"), ("grme_fy28", "p0"), ("grme_lt", "p0"), ("grpw_fy27", "p0"),
        ("grpw_fy28", "p0"), ("grpw_lt", "p0"), ("grac_nr", "p0"), ("grac_lt", "p0"), ("gres_nr", "p0"), ("gres_lt", "p0"), ("grot_nr", "p0"), ("grot_lt", "p0"),
        ("gm_fy27", "p1"), ("gm_lt", "p1")]
drivers = {"id": "drivers", "title": "驅動因子：四個事業群與機器人關節模組 → 合併營收與利潤", "blocks": [
    {"type": "theme", "title": "電力能源事業群營收（新台幣百萬元）× 情境 A／B／C 與毛利率（情境 B）：FY2026–FY2032", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1",
     "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：", f"@PL!A{B['pw']}"], "y": pl("pw", s, "F"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['gm']}", "（情境 B）"], "y": pl("gm", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "長條＝三情境的電力能源事業群營收（資料中心與電網工程帶動，情境分化最大）；折線＝情境 B 合併毛利率（右軸）。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"] for f, fm in SCNF]
             + [[f"@In!B{inr('scn_w')}", f"@In!D{inr('scn_w')}|p0", f"@In!E{inr('scn_w')}|p0", f"@In!F{inr('scn_w')}|p0"]]},
    {"type": "table", "caption": "營收推導（情境 B；新台幣百萬元）：事業群與子列 → 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['me_core']}-{B['gr']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n0"] * len(STD[3:]),
                "row_fmt": {str(B["gr"]): {c: "p1" for c in STD[3:]}}}},
    {"type": "table", "caption": "機器人關節模組推導（情境 B）：線模型無框力矩馬達市場 × 匯率 × 模組對馬達價值倍數 × 份額 × 爬坡", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rows": [[f"@PL!A{B['fmkt']}"] + [f"@PL!{c}{B['fmkt']}|n0" for c in STD[3:]], [f"@PL!A{B['rob']}"] + [f"@PL!{c}{B['rob']}|n0" for c in STD[3:]],
              [f"@PL!A{B['pai']}"] + [f"@PL!{c}{B['pai']}|p2" for c in STD[3:]]]},
    {"type": "h3", "text": "一、機電系統事業群與機器人關節模組"},
    ptab("有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）",
         (("grme_fy27_B", "p0"), ("grme_fy28_B", "p0"), ("grme_lt_B", "p0"), ("grw_adj", "p0"), ("mod_k", "n2"), ("rshr_B", "p1"), ("ramp_fy27", "p0"), ("ramp_fy28", "p0"),
          ("ramp_fy29", "p0"), ("fx", "n2"))),
    {"type": "h3", "text": "二、電力能源、空調科技、能源暨系統自動化與其他"},
    ptab("有敏感度區間的參數", (("grpw_fy27_B", "p0"), ("grpw_fy28_B", "p0"), ("grpw_lt_B", "p0"), ("grac_nr_B", "p0"), ("grac_lt_B", "p0"), ("gres_nr_B", "p0"), ("gres_lt_B", "p0"),
                             ("grot_nr_B", "p0"), ("grot_lt_B", "p0"), ("mix_powr", "p1"), ("mix_airc", "p1"), ("mix_esas", "p1"), ("mix_oths", "p1"))),
    {"type": "h3", "text": "三、當年度錨點、利潤結構與全公司（現金流、長期投資、折現）"},
    ptab("有敏感度區間的參數", (("q4_adj", "p0"), ("gm_q4", "p1"), ("opx_q4", "p1"), ("nonop_q4", "n0"), ("da_est", "n0"), ("cx_est", "n0"), ("gm_fy27_B", "p1"), ("gm_lt_B", "p1"),
                             ("gm_adj", "p1"), ("opx_el", "n2"), ("nonop_x", "n0"), ("tax_w", "p1"), ("nci_r", "p1"), ("fc_da", "p1"), ("fc_cx", "p1"), ("fc_wc", "p0"),
                             ("pay_r", "p0"), ("inv_k", "p0"), ("divp_v", "n0"), ("beta", "n3"), ("erp", "p1"), ("kd", "p2"), ("g_adj", "p1"), ("ronic_sp", "p1"),
                             ("wacc_adj", "p1"), ("w_dcf", "p0"), ("pe_med", "n2"))),
    {"type": "table", "collapse": True, "summary": "展開：固定輸入（實績、資產負債、股數、折現常數）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag"] for k in ["oct_rev", "rev_q4", "sh_v", "cash_v", "debt_v", "lease_v", "inv_v", "mi_v", "eq_v", "stub_frac", "rf", "crp",
                                                                 "g_cap", "rel_k", "cons_eps"]]}]}

RE = wb["對帳"]
RC_END = find(RC, "FY2027 毛利率（模型 B）", exact=False)   # 其後一列為目標價對照（台股不公開），不引用
recon = {"id": "recon", "title": "對帳：法人預估、公司說法與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{RC_END}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "n2", "n2", ""],
                "row_fmt": {str(find(RC, "FY2026 營收", exact=False)): {c: "n0" for c in "BCD"}, str(find(RC, "FY2027 營收", exact=False)): {c: "n0" for c in "BCD"},
                            str(find(RC, "FY2027 營業利益率", exact=False)): {c: "p1" for c in "BCD"}, str(RC_END): {c: "p1" for c in "BCD"}}}},
    {"type": "note", "parts": ["分析師目標價對照依台股規則不在本頁列出（見 xlsx Recon 頁）。"]},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（共用零組件線）與多角化比重", "head": [f"@對帳!{c}2" for c in "ABCGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE.max_row}", "cols": ["A", "B", "C", "G", "I"], "fmts": ["", "", "p1", "tag", ""]}}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"],
                             ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價、利率與倍數的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n2"), ("fx", "n3"), ("rf", "p2"), ("pe_med", "n2"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未取得」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：標為「未取得」的項目", "sheets": {"Hist": ["A"], "Q": ["A"], "對帳": ["A"]}, "empty": "沒有標為未取得的項目。"}]}

cfg = {"company": "東元電機 TECO", "ticker": "1504.TW", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "資料中心與電網帶動的電力能源接單、大型馬達循環與帳上長期投資，能否支持高於現價的價值；機器人關節模組（實體 AI）對結論有多重要",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：電力能源與大型馬達維持高成長、毛利率回升、關節模組取得份額）"}, {"key": "B", "name": "情境 B（基準）"},
                     {"key": "C", "name": "情境 C（保守：資料中心建置放緩、工業馬達循環回落、毛利率下滑）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}

# ---- 不得引用目標價儲存格（台股） ----
FORBID = set()
for k in ("dcfr", "cu", "ca", "tps"): FORBID |= {f"Val!{c}{VR[k]}" for c in "BCDE"}
for k in ("tp", "dcf", "cmp", "cons", "bnd", "pe"): FORBID.add(f"Val!B{VR[k]}")
for k in ("eq", "psv", "d12", "alt"):
    t = D.cell(DBR[k], 1).value
    FORBID |= {f"DCF!B{find(D, t, s0)}" for s0 in (DA, DB, DC)}
FORBID |= {f"Sens!{c}{r}" for c in "DF" for r in range(SH, SE.max_row + 1)} | {"Sens!B2", "Sens!D2"}
FORBID |= {f"Recon!{c}{r}" for r in range(1, RC.max_row + 1) if "目標價" in str(RC.cell(r, 1).value) and "反解" not in str(RC.cell(r, 1).value) and r < RV0 for c in "BCD"}
FORBID |= {f"In!{c}{inr('cons_tp')}" for c in "DEF"}
FORBID |= {f"README!A{r}" for r in range(1, RD.max_row + 1) if re.search(r"目標價 [\d,.]+ ?元|DCF [\d,.]+、|升一級／降一級）", str(RD.cell(r, 1).value))}
assert "README!A4" in FORBID and "README!A5" in FORBID, FORBID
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
for sec_ in cfg["sections"]:
    for b_ in sec_["blocks"]:
        rg = b_.get("rowgen")
        if rg:
            a, _, z = rg["rows"].partition("-")
            refs |= {f"{rg['sheet']}!{c}{r}" for c in rg["cols"] for r in range(int(a), int(z or a) + 1)}
        if b_.get("type") == "tornado":
            refs |= {f"Sens!{b_['value_col']}{r}" for r in map(int, b_["rows"].split(","))}
bad = sorted(refs & FORBID)
assert not bad, f"html.json 引用了目標價儲存格：{bad}"
# README A 欄的文字列（命題、失效條件、命題回覆、估值邊界）也不得含目標價字樣
for r_ in refs:
    sh, _, co = r_.partition("!")
    v = wb[sh][co].value
    assert not (isinstance(v, str) and re.search(r"目標價 [\d,.]+ ?元", v)), (r_, v)
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X, f"引用 {len(refs)} 格；目標價儲存格 0 格")
