# 產生 physical_ai/xpeng/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/xpeng/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/xpeng/html.json
import glob, json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
X = sys.argv[1] if len(sys.argv) > 1 else sorted(glob.glob(os.path.join(HERE, "dist", "*.xlsx")))[0]
wb = openpyxl.load_workbook(X, data_only=True)
P, V, I, D, SE, RC, Q, RE, RK = wb["PL"], wb["Val"], wb["In"], wb["DCF"], wb["Sens"], wb["Recon"], wb["Q"], wb["對帳"], wb["Risk"]


def find(ws, text, start=1, col=1, exact=True):
    for r in range(start, ws.max_row + 1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and (v == text if exact else v.startswith(text)):
            return r
    raise KeyError(f"{ws.title}: {text}")


IN = {I.cell(r, 1).value: r for r in range(1, I.max_row + 1) if isinstance(I.cell(r, 1).value, str)}
def inr(k): return IN[k]

LAB = dict(mkt="命題模組：中國城市 NOA 新車數（萬台；線 1b 下游取數）", pen="中國城市 NOA 滲透率（線 1b 下游取數）", dom="國內交付量（千台）", ov="海外交付量（千台）", dlv="交付量合計（千台）",
           asp="單車營收（千元人民幣／台）", hu="人形機器人 IRON 出貨（台）", hpx="全尺寸人形售價（美元／台；線 4 下游取數）", veh="汽車銷售營收", svx="服務及其他：既有業務（子列）",
           hum="服務及其他：人形機器人 IRON（命題子列）", sv="服務及其他營收", rev="營收（合併）", chk="檢查：分部合計 − 合併營收（應為 0）", chk2="檢查：子列合計 − 服務及其他（應為 0）", gr="營收年增率",
           cogs="營業成本", gp="毛利", gm="毛利率", vmg="車輛毛利率", rd="研發費用", sga="銷售及管理費用", oth="其他營業收益淨額（其他收益＋衍生負債公允價值變動）",
           ox="營業費用（研發＋銷管 − 其他營業收益淨額）", op="營業利益（公司口徑）", opm="營業利益率", oi="其他收入淨額（業外：利息、投資、匯兌、權益法）", pbt="稅前利益", tax="所得稅",
           ni="稅後淨利", nm="淨利率", nig="淨利年增率", sh="加權平均股數（百萬股）", eps="EPS（基本及稀釋，人民幣元）", da="折舊攤銷", cx="資本支出", dwc="營運資金增加",
           fcff="FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", div="股利", fcfad="自由現金流扣股利（收支關卡用）", pai="人形機器人占合併營收比重")
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm); PR[s] = {k: find(P, t, h) for k, t in LAB.items()}; PR[s]["hdr"] = h + 1
B = PR["B"]
STD = list("CDEFGHIJKL")   # FY2023 … FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VL = dict(dcfr="DCF 情境價值推到 12 個月後（港元）", cu="Comparable（未調整）：同業 EV ÷ 營收中位數 × FY2027 營收 ＋ 淨現金（港元）", ca="Comparable（相對倍數調整後，進加權）",
          tps="各情境目標價（DCF 權重 × DCF ＋ (1 − DCF 權重) × Comparable）", tp="加權目標價（港元）", dcf="DCF 目標價（情境加權，港元）", cmp="Comparable 目標價（EV ÷ 營收，情境加權，進加權，港元）",
          cmpu="Comparable 目標價（未調整，情境加權，港元）", px="現價（In 頁 px，港元）", up="上檔空間", rt="估值評等（只看上檔空間）",
          gate="收支關卡：FY2026–FY2030 自由現金流扣股利合計（百萬人民幣；情境 A／B／C）", gj="入不敷出判定", rec="投資建議",
          lq="期間流動性：情境 B 最低年末淨現金（2026-12 至 FY2030，百萬人民幣；不含新增舉債）", dist="距最近級距邊界（百分點）", bnd="翻轉目標價：升一級／降一級（港元）",
          a1="上檔三段歸因：DCF 貢獻", a2="上檔三段歸因：未調整 Comparable 貢獻", a3="上檔三段歸因：相對倍數調整貢獻", pd2="期間：持有（股價日 → 目標價時點，年）", wk="WACC／ke／g／RONIC",
          evs="現行 EV ÷ 近四季營收：小鵬汽車", evm="同業 EV ÷ 近四季營收中位數（4 家）", rel="現行相對倍數（小鵬汽車 ÷ 同業中位數）",
          sg1="對照（不進估值）：理想汽車", sg2="對照（不進估值）：智慧車敘事中位數（小米、Tesla）",
          ipe="隱含 EV ÷ FY2027 營收（加權目標價，情境 B 營收）", pe="隱含 P/E：加權目標價 ÷ 情境 B FY2030 EPS（港元換算）",
          cons="市場共識目標價（顯示用；賣方平均，港元；2026-09-29，第三季財報前）", pai="實體 AI 狹義分部（人形機器人）占合併營收：情境 B FY2030",
          pav="人形機器人占加權目標價（近似：情境 B FY2027 人形營收 ÷ 合併營收 × Comparable 權重）")
VR = {k: find(V, t) for k, t in VL.items()}
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")
def iv(k, f=""): return f"@In!E{inr(k)}" + (f"|{f}" if f else "")
def il(k): return f"@In!B{inr(k)}"
def nourl(sh, coord, f=""):
    v = wb[sh][coord].value
    return "（出處含網址，見 xlsx）" if isinstance(v, str) and "http" in v else f"@{sh}!{coord}" + (f"|{f}" if f else "")

DK = {k: find(D, t) for k, t in dict(ke="ke（股權成本）", e="股權市值 E（百萬人民幣）", dd="負債 D（借款＋融資租賃）", kd="稅後 kd", wacc="WACC", g="永續成長率 g（上限 3% 與 rf 取小）", ronic="RONIC",
                                       nc="淨現金（2026-09-30）＝現金部位 − 借款 − 融資租賃").items()}
DB = find(D, "情境 B（基準）")
DBR = {k: find(D, t, DB) for k, t in dict(pvx="明確期現值合計", tv="終值（FY2032 年底）", pvtv="終值現值", ev="企業價值 EV", stub="＋Stub 期 FCFF（2026 年第四季＝FY2026 模型 FCFF − 前九個月推導值）",
                                          eq="股權價值（百萬人民幣）", psv="每股價值（評價日，人民幣）", d12="DCF 情境價值推到 12 個月後（港元；×(1＋ke)^t − 期間股利）", tvsh="終值占 EV",
                                          alt="終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（港元，推到 12 個月後）").items()}
DA, DC = find(D, "情境 A（樂觀）"), find(D, "情境 C（保守）")
def dsc(k):
    t = D.cell(DBR[k], 1).value
    return [f"@DCF!B{find(D, t, DA)}", f"@DCF!B{DBR[k]}", f"@DCF!B{find(D, t, DC)}"]

# Sens：表頭第 7 列、案例第 8 列起；E 欄加權目標價、F 欄相對基準
s_rows = [r for r in range(8, SE.max_row + 1) if isinstance(SE.cell(r, 6).value, (int, float))]
lo = [r for r in s_rows if str(SE.cell(r, 1).value).endswith("（低）")]
hi = [r for r in s_rows if str(SE.cell(r, 1).value).endswith("（高）")]
oth = [r for r in s_rows if r not in lo and r not in hi]
s_end = max(s_rows)
TOR = {"type": "tornado", "sheet": "Sens", "label_col": "A", "value_col": "F", "fmt": "sp1"}
def big(rs): return [r for r in rs if abs(SE.cell(r, 6).value) >= 0.1]
def small(rs): return [r for r in rs if abs(SE.cell(r, 6).value) < 0.1]
def main_tor(side, rs):
    if big(rs):
        return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（變動達兩位數百分比的案例）", rows=",".join(map(str, big(rs))))
    return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（沒有變動達兩位數百分比的案例；列出影響最大者）", rows=",".join(map(str, sorted(rs, key=lambda r: -abs(SE.cell(r, 6).value))[:1])))
sens_blocks = [main_tor("低", lo), main_tor("高", hi), {"type": "note", "parts": ["@Sens!A1"]},
               {"type": "note", "parts": ["@README!A11"]},
               {"type": "kv", "items": [["建置快照代號", "@Sens!D2"], ["@Sens!A3", "@Sens!D3"]]}]
if oth:
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、終值替代法", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in small(rs) if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True, summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（加權目標價、DCF 目標價、估值評等、情境 B 收支合計與投資建議）",
                    "head": ["@Sens!A7", "@Sens!B7", "@Sens!E7", "@Sens!F7", "@Sens!G7", "@Sens!H7", "@Sens!I7", "@Sens!J7", "@Sens!K7"],
                    "rowgen": {"sheet": "Sens", "rows": f"8-{s_end}", "cols": ["A", "B", "E", "F", "G", "H", "I", "J", "K"], "fmts": ["", "", "n2", "sp1", "n2", "sp1", "", "n0", ""]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n2"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [f"@Val!A{VR['dcf']}", vv("dcf", "B", "n2"), ""],
                  [f"@Val!A{VR['cmp']}", vv("cmp", "B", "n2"), ""],
                  [il("px"), iv("px", "n2"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等", vv("rt"), "（只看上檔空間）；收支關卡", vv("gj"), "：情境 B 自由現金流扣股利 FY2026–FY2030 合計 ", vv("gate", "C", "n0"),
                 " 百萬人民幣；投資建議", vv("rec"), "。上檔一半以上來自同業營收倍數 ", vv("evm", "B", "n2"), " 倍（小鵬現行 ", vv("evs", "B", "n2"), " 倍）這個類比；只看情境 C 的目標價為 ", vv("tps", "D", "n2"), " 港元。"]}

thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "營收依分部堆疊（百萬人民幣）與營業利益率：FY2023–FY2032（情境 B）", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.3,
     "total": pl("rev"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k), "color": c} for k, c in (("veh", "#0b7a80"), ("svx", "#6fa8dc"), ("hum", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}"], "y": pl("opm"), "axis": "r", "color": "#3b3838", "labels": True},
               {"name": [f"@PL!A{B['vmg']}"], "y": pl("vmg"), "axis": "r", "color": "#b4472f", "dash": True}],
     "caption": "堆疊＝汽車銷售、服務及其他（既有業務）與人形機器人命題子列（合計等於合併營收）。實線＝營業利益率、虛線＝車輛毛利率（右軸）。FY2026 起為模型（情境 B）。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：捕捉率（情境 B ", iv("capt_B", "n2"), "）、車輛毛利率每年變化（", iv("vmd_B", "p1"), "）、研發與銷管費用對營收成長的彈性（", iv("e_rd", "n2"), "、", iv("e_sga", "n2"), "）、同業營收倍數（", vv("evm", "B", "n2"), " 倍）。"],
        "@README!A8"]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A9"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n2"), " 港元（DCF ", vv("dcf", "B", "n2"), "、Comparable ", vv("cmp", "B", "n2"), "），對現價 ", iv("px", "n2"), " 港元上檔 ", vv("up", "B", "sp1"),
         "，估值評等", vv("rt"), "、投資建議", vv("rec"), "。"],
        ["上檔來源：DCF 貢獻 ", vv("a1", "B", "sp1"), "、Comparable 貢獻 ", vv("a2", "B", "sp1"), "。市場給小鵬的營收倍數 ", vv("evs", "B", "n2"), " 倍，為同業中位數 ", vv("evm", "B", "n2"),
         " 倍的 ", vv("rel", "B", "n2"), "；同為重估中的理想現行只有 ", vv("sg1", "B", "n2"), " 倍。結論承重在這個類比。"],
        ["獲利拐點：情境 B 的營業利益 FY2025 ", f"@PL!E{B['op']}|n0", " → FY2026 ", f"@PL!F{B['op']}|n0", " → FY2028 ", f"@PL!H{B['op']}|n0", " → FY2030 ", f"@PL!J{B['op']}|n0", " 百萬人民幣；情境 C 到 FY2032 仍為 ", f"@PL!L{PR['C']['op']}|n0", "。"],
        ["收支：情境 B FY2026–FY2030 自由現金流合計 ", vv("gate", "C", "n0"), " 百萬人民幣，收支關卡", vv("gj"), "；情境 C 合計 ", vv("gate", "D", "n0"), "。"],
        "@README!A6"]},
    {"type": "h3", "text": "範圍"},
    {"type": "note", "parts": ["@README!A7"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "四個目標價與現價（港元；豎線＝現價）", "fmt": "n2",
     "items": [{"label": f"@Val!A{VR['dcf']}", "value": vv("dcf"), "series": 1}, {"label": f"@Val!A{VR['cmp']}", "value": vv("cmp"), "series": 2},
               {"label": f"@Val!A{VR['tp']}", "value": vv("tp"), "series": 0}, {"label": f"@Val!A{VR['cons']}", "value": vv("cons"), "series": 3}],
     "ref": {"label": il("px"), "value": iv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "note", "parts": ["@README!A5"]},
    {"type": "note", "parts": ["@README!A10"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("dcf", "n2"), ("cmp", "n2"), ("cmpu", "n2"), ("tp", "n2"), ("cons", "n2"), ("px", "n2"), ("up", "sp1"), ("rt", ""), ("gj", ""), ("rec", ""), ("lq", "n0"), ("dist", "n1"), ("bnd", ""))]},
    {"type": "table", "caption": "情境目標價（港元）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3", "@Val!E3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['dcfr']}-{VR['tps']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "n2", "n2", "n2"]}},
    {"type": "table", "caption": "收支關卡（百萬人民幣）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3"],
     "rows": [[f"@Val!A{VR['gate']}", vv("gate", "B", "n0"), vv("gate", "C", "n0"), vv("gate", "D", "n0")]]},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "DCF 彙總（百萬人民幣；每股為港元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("ev", "n0"), ("eq", "n0"), ("d12", "n2"), ("tvsh", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：DCF 其他項目與折現率組成", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n0"), ("tv", "n0"), ("pvtv", "n0"), ("stub", "n0"), ("psv", "n2"), ("alt", "n2"))]
             + [[il(k), iv(k, f), "", ""] for k, f in (("rf", "p2"), ("beta", "n2"), ("erp", "p1"), ("crp", "p2"), ("sh_v", "n1"), ("hkcny", "n4"))]
             + [[f"@DCF!A{DK['nc']}", f"@DCF!B{DK['nc']}|n0", "", ""], [f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n0", "", ""], [f"@DCF!A{DK['dd']}", f"@DCF!B{DK['dd']}|n0", "", ""]]},
    {"type": "table", "caption": "上檔三段歸因與倍數", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("pd2", "n2"), ("evs", "n2"), ("evm", "n2"), ("rel", "n2"), ("sg1", "n2"), ("sg2", "n2"), ("ipe", "n2"), ("pe", "n1"), ("wk", ""), ("pai", "p1"), ("pav", "p2"))]},
    {"type": "table", "collapse": True, "summary": "展開：同業 EV ÷ 近四季營收", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!I3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"I{inr(k)}")] for k in ("ev_byd", "ev_geely", "ev_leap", "ev_nio", "ev_med", "ev_li", "ev_xm", "ev_tsla", "ev_self")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與目標價規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_dcf", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n2"), ("t_tgt", "n2"), ("tp_cons", "n2"))]}]}

rv0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{rv0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{rv0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

def prow(lab, k, f): return [lab] + [f"@PL!{c}{B[k]}|{f}" for c in STD]
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "營收（百萬人民幣）× 情境 A／B／C 與營業利益率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境營收；折線＝情境 B 營業利益率（右軸）。FY2023–FY2025 為實績（三情境相同），分化從 FY2026 的第四季指引開始。"},
    {"type": "note", "parts": ["會計口徑：US GAAP（公司法定財報準則），即 GAAP 口徑；公司另揭露 Non-GAAP（加回股份支付與或有對價衍生負債公允價值變動），本表不用，因 DCF 與評價都以法定口徑計。營業利益與公司的營業虧損同口徑，其他收益與衍生負債公允價值變動列在營業費用的減項；業外為利息、投資、匯兌與權益法損益。"]},
    {"type": "table", "caption": "標準損益表（US GAAP 口徑；百萬人民幣，EPS 為人民幣元）：FY2023–FY2025 實績、FY2026 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [prow(f"@PL!A{B['rev']}", "rev", "n0"), prow(f"@PL!A{B['gr']}", "gr", "p1"), prow(f"@PL!A{B['cogs']}", "cogs", "n0"), prow(f"@PL!A{B['gp']}", "gp", "n0"),
              prow(f"@PL!A{B['gm']}", "gm", "p1"), prow(f"@PL!A{B['ox']}", "ox", "n0"), prow(f"@PL!A{B['op']}", "op", "n0"), prow(f"@PL!A{B['opm']}", "opm", "p1"),
              prow(f"@PL!A{B['oi']}", "oi", "n0"), prow(f"@PL!A{B['pbt']}", "pbt", "n0"), prow(f"@PL!A{B['tax']}", "tax", "n0"), prow(f"@PL!A{B['ni']}", "ni", "n0"),
              prow(f"@PL!A{B['nm']}", "nm", "p1"), prow(f"@PL!A{B['eps']}", "eps", "n2"), prow(f"@PL!A{B['nig']}", "nig", "p1")]},
    {"type": "table", "caption": "比率區（情境 B）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [prow(f"@PL!A{B[k]}", k, "p1") for k in ("gr", "gm", "opm", "nm", "nig")]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "營收（百萬人民幣）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（百萬人民幣）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "營業利益率", "fmt": "p1", "rows": {s: pl("opm", s, "F") for s in "ABC"}},
                 {"name": "EPS（人民幣元）", "fmt": "n2", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣股利（百萬人民幣；收支關卡用）", "fmt": "n0", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流（百萬人民幣）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['fcfad']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n0"] * len(STD[3:])}}]}

def scn_row(f, fm): return [f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"]
def rng_rows(items): return [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in items]
F1 = STD[3:]
drivers = {"id": "drivers", "title": "驅動因子：中國城市 NOA 新車 → 國內交付；海外交付；單車營收 → 營收", "blocks": [
    {"type": "theme", "title": "交付量（千台）依國內、海外堆疊與中國城市 NOA 新車數（萬台，智慧車線）：FY2026–FY2032（情境 B）", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "n0", "stack": True, "pad": 1.3,
     "total": pl("dlv", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("dom", "#0b7a80"), ("ov", "#6fa8dc"))],
     "lines": [{"name": [f"@PL!A{B['mkt']}"], "y": pl("mkt", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝情境 B 的國內與海外交付量（合計等於交付量合計）；折線＝智慧車線模型的中國城市 NOA 新車數（右軸，萬台）。國內交付只吃到 NOA 新車成長的一部分（捕捉率）。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [scn_row(f, fm) for f, fm in (("del_q4", "n1"), ("rev_q4", "n0"), ("capt", "n2"), ("gov", "p0"), ("dasp", "p1"), ("gsv", "p0"), ("vmd", "p1"),
                                           ("pen_fy26", "p1"), ("pen_fy28", "p1"), ("pen_fy30", "p1"), ("pen_fy32", "p1"), ("hum_ship_fy28", "n0"), ("hum_ship_fy30", "n0"), ("hum_ship_fy32", "n0"), ("hum_px_fy30", "n0"))]},
    {"type": "table", "caption": "分部營收推導（情境 B；百萬人民幣）：NOA 新車 → 國內交付；加海外 → 交付量 × 單車營收＝汽車銷售；服務及其他（既有＋人形子列）→ 合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in F1],
     "rowgen": {"sheet": "PL", "rows": f"{B['mkt']}-{B['gr']}", "cols": ["A"] + F1, "fmts": [""] + ["n0"] * len(F1),
                "row_fmt": {str(B["gr"]): {c: "p1" for c in F1}, str(B["pen"]): {c: "p1" for c in F1}, str(B["dom"]): {c: "n1" for c in F1}, str(B["ov"]): {c: "n1" for c in F1},
                            str(B["dlv"]): {c: "n1" for c in F1}, str(B["asp"]): {c: "n1" for c in F1}}}},
    {"type": "table", "caption": "毛利與費用推導（情境 B；百萬人民幣）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in F1],
     "rowgen": {"sheet": "PL", "rows": f"{B['cogs']}-{B['opm']}", "cols": ["A"] + F1, "fmts": [""] + ["n0"] * len(F1),
                "row_fmt": {str(B["gm"]): {c: "p1" for c in F1}, str(B["vmg"]): {c: "p1" for c in F1}, str(B["opm"]): {c: "p1" for c in F1}}}},
    {"type": "h3", "text": "一、汽車銷售（交付量與單車營收）"},
    {"type": "table", "caption": "有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": rng_rows((("del_q4_B", "n1"), ("rev_q4_B", "n0"), ("ov_fy26", "n0"), ("capt_B", "n2"), ("gov_B", "p0"), ("fade_ov", "n2"), ("dasp_B", "p1"), ("pen_fy26_B", "p1"), ("pen_fy27_B", "p1"), ("pen_fy30_B", "p1"), ("pen_fy32_B", "p1")))},
    {"type": "h3", "text": "二、服務及其他與人形機器人"},
    {"type": "table", "caption": "有敏感度區間的參數", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": rng_rows((("sv_q4", "n0"), ("gsv_B", "p0"), ("fade_sv", "n2"), ("gm_sv", "p0"), ("hum_shr", "p1"), ("hum_ramp_fy27", "n2"), ("hum_ramp_fy28", "n2"), ("hum_gm", "p0")))},
    {"type": "h3", "text": "三、毛利與費用"},
    {"type": "table", "caption": "有敏感度區間的參數", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": rng_rows((("vm_q4", "p1"), ("vmd_B", "p1"), ("vm_adj", "p1"), ("rd_q4", "n0"), ("sga_q4", "n0"), ("oth_q4", "n0"), ("e_rd", "n2"), ("e_sga", "n2"), ("oth_lt", "n0"), ("nonop_q4", "n0"), ("nonop_lt", "n0"), ("tax_q4", "n0"), ("tax_w", "p0")))},
    {"type": "h3", "text": "四、全公司（現金流、折現、評價）"},
    {"type": "table", "caption": "有敏感度區間的參數", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": rng_rows((("wc_fy26", "n0"), ("fc_da", "p1"), ("fc_cx", "p1"), ("fc_wc", "p0"), ("beta", "n2"), ("erp", "p1"), ("g_cap", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("sh_v", "n1"), ("cash_v", "n0"),
                       ("ev_med", "n2"), ("rel_k", "n2"), ("w_dcf", "p0")))},
    {"type": "table", "collapse": True, "summary": "展開：固定輸入（實績、換算值）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag"] for k, f in (("hum_px_fy26", "n0"), ("sh_fy26", "n1"), ("pay_r", "p0"), ("fx_hk", "n4"), ("fx_cn", "n4"), ("hkcny", "n4"), ("debt_v", "n0"), ("lease_v", "n0"), ("fcf_9m", "n0"), ("rf", "p2"), ("crp", "p2"), ("kd", "p2"))]}]}

q_end = find(Q, "加權平均普通股（百萬股）")
recon = {"id": "recon", "title": "對帳：公司指引、實績、市場共識與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{find(RC, '前九個月推導自由現金流', exact=False)}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "n2", "n2", ""],
                "row_fmt": {str(find(RC, t, exact=False)): {c: "p1" for c in "BCD"} for t in ("FY2027 交付量年增", "FY2030 小鵬國內交付", "FY2028 營業利益率")}}},
    {"type": "table", "caption": "季度損益與分部對帳（百萬人民幣；交付量千台）", "head": [f"@Q!{c}2" for c in "ABCDEF"],
     "rowgen": {"sheet": "Q", "rows": f"3-{q_end}", "cols": list("ABCDEF"), "fmts": [""] + ["n1"] * 5}},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（智慧車線、人形機器人線、Robotaxi 線）", "head": [f"@對帳!{c}2" for c in "ABCDGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE.max_row}", "cols": ["A", "B", "C", "D", "G", "I"], "fmts": ["", "", "", "", "tag", ""]}}]}

status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D2"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價、匯率與折現率的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n2"), ("fx_hk", "n4"), ("fx_cn", "n4"), ("rf", "p2"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未取得」「未找到」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：標為「未取得」的項目", "sheets": {"Risk": ["C"], "對帳": ["A", "C"], "README": ["A"]}, "empty": "沒有標為未取得的項目。"},
    {"type": "scan", "needle": "未找到", "collapse": True, "summary": "展開：標為「未找到」的項目", "sheets": {"Risk": ["C"], "README": ["A"]}, "empty": "沒有標為未找到的項目。"}]}

cfg = {"company": "小鵬汽車 XPeng", "ticker": "9868.HK", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "交付量放大後，車輛毛利與費用槓桿能否讓汽車本業轉盈；自研智駕被標配化之後，小鵬還能吃到多少城市 NOA 新車的成長；人形機器人與 Robotaxi 值多少",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：中國城市 NOA 讀智慧車線高、捕捉率高、海外翻倍、車輛毛利率每年改善）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（保守：中國城市 NOA 讀智慧車線低、捕捉率低、價格戰）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
