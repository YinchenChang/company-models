# 產生 physical_ai/li_auto/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/li_auto/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/li_auto/html.json
import glob, json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
X = sys.argv[1] if len(sys.argv) > 1 else sorted(glob.glob(os.path.join(HERE, "dist", "*.xlsx")))[0]
wb = openpyxl.load_workbook(X, data_only=True)
P, V, I, D, SE, RC = wb["PL"], wb["Val"], wb["In"], wb["DCF"], wb["Sens"], wb["Recon"]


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

LAB = dict(mkt="中國乘用車國內零售（線模型；萬台）", shr="理想占中國零售比重（交付量 ÷ 零售）", dele="交付量（台）", asp="每台車輛銷售收入（萬人民幣）",
           veh="車輛銷售（Vehicle sales）營收", oth="其他銷售及服務（Other sales and services）營收", rev="營收（合併）",
           chk1="檢查：交付量 × 每台收入 − 車輛銷售（應為 0）", chk2="檢查：分部合計 − 合併營收（應為 0）", gr="營收年增率", noa="中國城市 NOA 滲透率（線模型基準）", vm="車輛毛利率",
           cogs="營業成本", gp="毛利", gpm="毛利率", rd="研發費用", sga="銷售及管理費用", ooi="其他營業收益淨額", opex="營業費用（研發＋銷管 − 其他營業收益）",
           op="營業利益", opm="營業利益率", nonop="業外（利息及投資收益 − 利息費用＋其他）", pbt="稅前利益", tax="所得稅", pat="稅後淨利", nci="非控股權益損益",
           ni="歸屬普通股股東淨利", nim="淨利率（歸屬普通股股東）", nig="淨利年增率", sh="股數（百萬股；歷史為稀釋加權平均）", eps="EPS（人民幣，稀釋）", epshk="EPS（港元，換算）",
           da="折舊攤銷", cx="資本支出", dwc="營運資金增加", fcff="FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", div="股利（現金支付年）",
           fcfad="自由現金流扣股利（收支關卡用）", nc="淨現金（年末；現金部位 − 借款）")
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = {k: find(P, t, h) for k, t in LAB.items()}; PR[s]["hdr"] = h + 1
B = PR["B"]
STD = list("CDEFGHIJKL")   # FY2023 … FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VT = dict(dcfr="DCF 情境價值推到 12 個月後（港元）", cu="Comparable（未調整）：同業 EV ÷ 營收中位數 × FY2027 營收＋淨現金（港元）", ca="Comparable（相對倍數調整後，進加權）",
          tps="各情境目標價（DCF 權重 × DCF ＋ (1 − DCF 權重) × Comparable）", tp="加權目標價（港元）", dcf="DCF 目標價（情境加權，港元）",
          cmp="Comparable 目標價（EV ÷ 營收＋淨現金，情境加權，進加權，港元）", cmpu="Comparable 目標價（未調整，港元）", px="現價（In 頁股價，港元）", up="上檔空間",
          rt="估值評等（只看上檔空間）", gate="收支關卡：FY2026–FY2030 自由現金流扣股利合計（百萬人民幣；情境 A／B／C）", gj="入不敷出判定", rec="投資建議",
          dist="距最近級距邊界（百分點）", bnd="翻轉目標價：升一級／降一級（港元）", a1="上檔三段歸因：DCF 貢獻", a2="上檔三段歸因：未調整 Comparable 貢獻",
          a3="上檔三段歸因：相對倍數調整貢獻", pd2="期間：持有（股價日 → 目標價時點，年）", wk="WACC／ke／g／RONIC", ncps="每股淨現金（DCF 口徑，港元；顯示用）",
          ncm="淨現金 ÷ 市值（DCF 口徑；顯示用）", ncp="每股淨現金再扣營運資金負值後（港元；顯示用）", ncw="扣除應付票據及帳款淨額後的淨現金（百萬人民幣；顯示用）", ncwp="扣除應付票據及帳款淨額後的每股淨現金（港元；顯示用）", evs="現行 EV ÷ 近四季營收（理想；顯示用）", evm="同業 EV ÷ 營收中位數（顯示用）",
          ievs="隱含 EV ÷ FY2027 營收（加權目標價；情境 B；顯示用）", pe="現價 ÷ 情境 B FY2028 EPS（港元；顯示用）",
          g2="含稅後業外收益、扣庫藏股買回的現金收支 FY2026–FY2030（情境 B；顯示用）", vsh="車輛銷售占 FY2025 營收（顯示用）")
VR = {k: find(V, t) for k, t in VT.items()}
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")

DB = find(D, "情境 B（基準）")
DK = {k: find(D, t) for k, t in dict(ke="ke（股權成本）", e="股權市值 E（百萬人民幣）", dd="負債 D（借款＋融資租賃）", kd="稅後 kd", wacc="WACC", g="永續成長率 g＝MIN(g_cap, rf)", ronic="RONIC",
                                       nc="淨現金（2026-09-30；DCF 口徑）＝現金部位 − 借款 − 融資租賃 − 非控股權益", nc2="淨現金（Comparable 口徑；另扣營業租賃，與同業 EV 一致）").items()}
DBR = {k: find(D, t, DB) for k, t in dict(pvx="明確期現值合計", tv="終值（FY2032 年底）", pvtv="終值現值", ev="企業價值 EV", stub="＋Stub 期 FCFF（FY2026 第四季模型值）", eq="股權價值（百萬人民幣）",
                                          psv="每股價值（評價日，港元）", d12="DCF 情境價值推到 12 個月後（港元；×(1＋ke)^t − 期間股利）", evsh="EV 占股權價值",
                                          alt="終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（港元，推到 12 個月後）").items()}
DA, DC = find(D, "情境 A（樂觀）"), find(D, "情境 C（保守）")
def dsc(k):
    t = D.cell(DBR[k], 1).value
    return [f"@DCF!B{find(D, t, DA)}", f"@DCF!B{DBR[k]}", f"@DCF!B{find(D, t, DC)}"]

# ---------------- 敏感度 ----------------
s0 = find(SE, "驅動") + 1
s_rows = [r for r in range(s0, SE.max_row + 1) if isinstance(SE.cell(r, 4).value, (int, float)) and isinstance(SE.cell(r, 5).value, (int, float))]
lo = [r for r in s_rows if str(SE.cell(r, 1).value).endswith("（低）")]
hi = [r for r in s_rows if str(SE.cell(r, 1).value).endswith("（高）")]
oth = [r for r in s_rows if r not in lo and r not in hi]
s_end = max(s_rows)
TOR = {"type": "tornado", "sheet": "Sens", "label_col": "A", "value_col": "E", "fmt": "sp1"}
def big(rs): return [r for r in rs if abs(SE.cell(r, 5).value) >= 0.1]
def main_tor(side, rs):
    if big(rs):
        return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（變動達兩位數百分比的案例）", rows=",".join(map(str, big(rs))))
    return dict(TOR, title=f"加權目標價相對基準：輸入取{side}值（沒有變動達兩位數百分比的案例；列出影響最大的三項）",
                rows=",".join(map(str, sorted(rs, key=lambda r: -abs(SE.cell(r, 5).value))[:3])))
sens_blocks = [main_tor("低", lo), main_tor("高", hi),
               {"type": "note", "parts": ["@Sens!A1"]},
               {"type": "kv", "items": [["@Sens!A3", "@Sens!D3"], ["@Sens!A7", "@Sens!D7"], ["@Sens!A6", "@Sens!D6|n2"]]}]
if oth:
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、營運價值為零、只看現金流折現、終值替代法", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in rs if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True,
                                summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（加權目標價、現金流折現目標價、估值評等與收支關卡）",
                    "head": [f"@Sens!{c}{s0 - 1}" for c in "ABDEFGHI"],
                    "rowgen": {"sheet": "Sens", "rows": f"{s0}-{s_end}", "cols": ["A", "B", "D", "E", "F", "G", "H", "I"], "fmts": ["", "", "n2", "sp1", "n2", "sp1", "", "n0"]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

r_zero = find(SE, "營運價值為零", exact=False); r_dcf1 = find(SE, "只看 DCF", exact=False)
hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n2"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [f"@Val!A{VR['dcf']}", vv("dcf", "B", "n2"), ""],
                  [f"@Val!A{VR['cmp']}", vv("cmp", "B", "n2"), ""],
                  [il("px"), iv("px", "n2"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等", vv("rt"), "（只看上檔空間）；收支關卡", vv("gj"), "（情境 B 自由現金流扣股利，FY2026–FY2030 合計 ", vv("gate", "C", "n0"),
                 " 百萬人民幣）。現價約等於每股淨現金 ", vv("ncps", "B", "n2"), " 港元（扣除應付票據及帳款淨額後為 ", vv("ncwp", "B", "n2"), " 港元）；上檔來自把本業用同業倍數計價，本業算零時目標價 ", f"@Sens!D{r_zero}|n2", " 港元。"]}

thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "營收依官方營收線堆疊（百萬人民幣）與車輛毛利率、營業利益率：FY2023–FY2032（情境 B）", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": pl("rev"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k), "color": c} for k, c in (("veh", "#0b7a80"), ("oth", "#c29a2b"))],
     "lines": [{"name": [f"@PL!A{B['vm']}"], "y": pl("vm"), "axis": "r", "color": "#b4472f", "labels": True},
               {"name": [f"@PL!A{B['opm']}"], "y": pl("opm"), "axis": "r", "color": "#3b3838", "dash": True}],
     "caption": "堆疊＝車輛銷售與其他銷售及服務（合計等於合併營收）。實線＝車輛毛利率、虛線＝營業利益率（右軸）。FY2023–FY2025 為實績，FY2026 為前三季實績加第四季公司指引，其後為模型。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：車輛毛利率（情境 B 自 FY2027 起 ", iv("vm_fy_B", "p1"), "）、理想占中國零售比重（情境 B 到 FY2030 為 ", iv("shr_fy30_B", "p1"),
         "）、同業企業價值對營收倍數（中位數 ", iv("evs_med", "n2"), " 倍）與淨現金。"],
        "@README!A8"]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A4"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n2"), " 港元（現金流折現 ", vv("dcf", "B", "n2"), "、同業比較 ", vv("cmp", "B", "n2"), "），對現價 ", iv("px", "n2"), " 港元上檔 ", vv("up", "B", "sp1"),
         "，估值評等", vv("rt"), "、投資建議", vv("rec"), "。"],
        ["市值約等於淨現金（未扣供應商帳款的口徑）：每股淨現金 ", vv("ncps", "B", "n2"), " 港元（淨現金對市值 ", vv("ncm", "B", "p0"), "）；扣除應付票據及帳款淨額後只有 ", vv("ncwp", "B", "n2"), " 港元。理想現行企業價值對營收 ", vv("evs", "B", "n2"), " 倍、同業中位數 ", vv("evm", "B", "n2"),
         " 倍。本業算零時目標價 ", f"@Sens!D{r_zero}|n2", " 港元（", f"@Sens!E{r_zero}|sp1", "）；只看現金流折現 ", f"@Sens!D{r_dcf1}|n2", " 港元。"],
        ["收支關卡：情境 B 的 FY2026–FY2030 自由現金流合計 ", vv("gate", "C", "n0"), " 百萬人民幣，", vv("gj"), "。FY2026 為 ", f"@PL!F{B['fcfad']}|n0", " 百萬人民幣（前三季實績＋第四季模型）；FY2027–FY2030 各年轉正但規模小（FY2027 ", f"@PL!G{B['fcfad']}|n0",
         "、FY2030 ", f"@PL!J{B['fcfad']}|n0", "），補不回 FY2026 的流出，五年合計為負。加回稅後利息收益並扣 2026 年買回為 ",
         vv("g2", "B", "n0"), " 百萬人民幣。"],
        ["本業獲利：情境 B 營業利益率 FY2027 ", f"@PL!G{B['opm']}|p1", "、FY2030 ", f"@PL!J{B['opm']}|p1", "；車輛毛利率的影響見敏感度一章。"],
        "@README!A6"]},
    {"type": "h3", "text": "範圍"},
    {"type": "note", "parts": ["@README!A7"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "四個目標價與現價（港元；豎線＝現價）", "fmt": "n2",
     "items": [{"label": f"@Val!A{VR['dcf']}", "value": vv("dcf"), "series": 1}, {"label": f"@Val!A{VR['cmp']}", "value": vv("cmp"), "series": 2},
               {"label": f"@Val!A{VR['tp']}", "value": vv("tp"), "series": 0}, {"label": il("cons_tp"), "value": iv("cons_tp"), "series": 1}],
     "ref": {"label": il("px"), "value": iv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("dcf", "n2"), ("cmp", "n2"), ("cmpu", "n2"), ("tp", "n2"), ("px", "n2"), ("up", "sp1"), ("rt", ""), ("gj", ""), ("rec", ""), ("dist", "n1"), ("bnd", ""))]
             + [[il("cons_tp"), iv("cons_tp", "n2")]]},
    {"type": "table", "caption": "情境目標價（港元）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3", "@Val!E3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['dcfr']}-{VR['tps']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "n2", "n2", "n2"]}},
    {"type": "table", "caption": "收支關卡（百萬人民幣）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3"],
     "rows": [[f"@Val!A{VR['gate']}", vv("gate", "B", "n0"), vv("gate", "C", "n0"), vv("gate", "D", "n0")], [f"@Val!A{VR['g2']}", "", vv("g2", "B", "n0"), ""]]},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "DCF 彙總（百萬人民幣；每股為港元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("ev", "n0"), ("stub", "n0"), ("eq", "n0"), ("psv", "n2"), ("d12", "n2"), ("evsh", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：DCF 其他項目與折現率組成", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n0"), ("tv", "n0"), ("pvtv", "n0"), ("alt", "n2"))]
             + [[il(k), iv(k, f), "", ""] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("sh_v", "n1"), ("fx_hk", "n4"))]
             + [[f"@DCF!A{DK[k]}", f"@DCF!B{DK[k]}|n0", "", ""] for k in ("nc", "nc2", "e", "dd")]},
    {"type": "table", "caption": "上檔三段歸因、淨現金與倍數", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("pd2", "n2"), ("ncps", "n2"), ("ncm", "p0"), ("ncp", "n2"), ("ncw", "n0"), ("ncwp", "n2"), ("evs", "n2"), ("evm", "n2"),
                                                              ("ievs", "n2"), ("pe", "x1"), ("wk", ""))]},
    {"type": "table", "collapse": True, "summary": "展開：同業企業價值對近四季營收與中位數", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!I3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"I{inr(k)}")] for k in ("evs_byd", "evs_xpeng", "evs_geely", "evs_leap", "evs_nio", "evs_med")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與目標價規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_dcf", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n2"), ("t_tgt", "n2"))]}]}

rvh = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。車輛毛利率平移以小數表示（負零點零一＝降一個百分點）。"]},
    {"type": "table", "caption": f"@Recon!A{rvh - 1}", "head": [f"@Recon!{c}{rvh}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{rvh + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n4", "n4", ""]}}]}

def prow(k, f): return [f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|{f}" for c in STD]
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "table", "caption": "標準損益表（US GAAP，即法定財報 GAAP 口徑；百萬人民幣，EPS 為人民幣）：FY2023–FY2025 實績、FY2026 前三季實績加第四季公司指引、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [prow("rev", "n0"), prow("gr", "p1"), prow("cogs", "n0"), prow("gp", "n0"), prow("gpm", "p1"), prow("opex", "n0"), prow("op", "n0"), prow("opm", "p1"),
              prow("nonop", "n0"), prow("pbt", "n0"), prow("tax", "n0"), prow("pat", "n0"), prow("nci", "n1"), prow("ni", "n0"), prow("nim", "p1"), prow("eps", "n2"),
              prow("epshk", "n2"), prow("nig", "p1")]},
    {"type": "note", "parts": ["會計口徑：US GAAP（公司法定財報準則；本表為 GAAP 口徑，未做 Non-GAAP 調整，股權報酬費用已在成本與費用內）。歷史年的營收、毛利與營業利益由各列相加，與公司揭露合計的差在四捨五入範圍內。淨利年增率在前一年為負時以前一年絕對值為分母，不代表成長率。"]},
    {"type": "theme", "title": "營收（百萬人民幣）× 情境 A／B／C 與營業利益率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境營收；折線＝情境 B 營業利益率（右軸）。實績與 FY2026 三情境相同，分化從 FY2027 開始。"},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "營收（百萬人民幣）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "毛利（百萬人民幣）", "fmt": "n0", "chart": True, "rows": {s: pl("gp", s, "F") for s in "ABC"}},
                 {"name": "營業利益（百萬人民幣）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "EPS（人民幣）", "fmt": "n2", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣股利（百萬人民幣；收支關卡用）", "fmt": "n0", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流與淨現金（百萬人民幣）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['nc']}", "cols": ["A"] + STD, "fmts": [""] + ["n0"] * len(STD)}}]}

FCS = list("FGHIJKL")
drivers = {"id": "drivers", "title": "驅動因子：中國零售 × 份額 × 每台收入 → 車輛銷售 → 合併營收", "blocks": [
    {"type": "theme", "title": "交付量（台；三情境）與理想占中國零售比重（情境 B）：FY2026–FY2032", "x": f"@PL!F{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": False, "pad": 1.3,
     "bars": [{"name": ["情境 ", s, "：交付量"], "y": pl("dele", s, "F"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['shr']}", "（情境 B）"], "y": pl("shr", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "長條＝三情境交付量；折線＝情境 B 理想占中國乘用車國內零售比重（右軸）。中國零售讀自智慧車線模型，份額為本模型假設。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"]
              for f, fm in (("mkt_fy26", "n0"), ("mkt_fy30", "n0"), ("shr_fy30", "p1"), ("asp_g", "p1"), ("vm_fy", "p1"))]},
    {"type": "table", "caption": "營收推導（情境 B；百萬人民幣）：零售 × 份額＝交付量，× 每台收入＝車輛銷售，加其他銷售及服務＝合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rowgen": {"sheet": "PL", "rows": f"{B['mkt']}-{B['vm']}", "cols": ["A"] + STD, "fmts": [""] + ["n0"] * len(STD),
                "row_fmt": {**{str(B[k]): {c: "p1" for c in STD} for k in ("gr", "noa", "vm")}, str(B["shr"]): {c: "p2" for c in STD}, str(B["asp"]): {c: "n1" for c in STD}}}},
    {"type": "table", "caption": "毛利到營業利益（情境 B；百萬人民幣）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rowgen": {"sheet": "PL", "rows": f"{B['cogs']}-{B['opm']}", "cols": ["A"] + STD, "fmts": [""] + ["n0"] * len(STD), "row_fmt": {str(B[k]): {c: "p1" for c in STD} for k in ("gpm", "opm")}}},
    {"type": "h3", "text": "一、FY2026 第四季（公司指引）"},
    {"type": "table", "caption": "有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("del_q4", "n0"), ("rev_q4", "n0"), ("vm_q4", "p1"), ("ox_q4", "p0"))]},
    {"type": "h3", "text": "二、車輛銷售與毛利（命題模組）"},
    {"type": "table", "caption": "有敏感度區間的參數", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in
              (("mkt_fy30_B", "n0"), ("shr_fy30_B", "p1"), ("asp_g_B", "p1"), ("vm_fy_B", "p1"), ("vm_sh", "p1"), ("noa_k", "n2"), ("g_oth", "p0"), ("om_r", "p1"),
               ("rd_el", "n2"), ("sga_el", "n2"), ("ooi_f", "n0"))]},
    {"type": "h3", "text": "三、全公司（損益下半段、現金流、折現）"},
    {"type": "table", "caption": "有敏感度區間的參數", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in
              (("nint_y", "p1"), ("tax_w", "p0"), ("da_fy26", "n0"), ("da_r", "p1"), ("fc_cx", "p1"), ("fc_wc", "p0"), ("wc_reset", "n0"), ("sh_v", "n1"),
               ("beta", "n3"), ("erp", "p1"), ("g_cap", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("w_dcf", "p0"), ("rel_k", "n2"))]},
    {"type": "table", "collapse": True, "summary": "展開：固定輸入（匯率、線模型讀值、資產負債表）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag"] for k, f in (("fx_hk", "n4"), ("asp_base", "n2"), ("noa_pen_fy26", "p1"), ("noa_pen_fy27", "p1"), ("noa_pen_fy28", "p1"), ("noa_pen_fy30", "p1"),
                                                                     ("noa_pen_fy32", "p1"), ("cash_v", "n0"), ("debt_v", "n1"), ("lease_fin", "n1"), ("lease_op", "n1"), ("mi_v", "n1"),
                                                                     ("nci_f", "n0"), ("bb_fy26", "n0"))]}]}

RE = wb["對帳"]
re_end = find(RE, "實體 AI 分部比重") - 2
recon = {"id": "recon", "title": "對帳：市場共識、公司揭露與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{find(RC, '加權目標價 vs 賣方平均目標價（港元）')}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "n2", "n2", ""]}},
    {"type": "table", "caption": "@對帳!A1", "head": [f"@對帳!{c}2" for c in "ABCDEFH"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{re_end}", "cols": ["A", "B", "C", "D", "E", "F", "H"], "fmts": ["", "", "n3", "n3", "n3", "", ""]}},
    {"type": "table", "caption": f"@對帳!A{re_end + 2}", "head": ["項目", "數值", "說明"],
     "rows": [[f"@對帳!A{re_end + 3}", f"@對帳!B{re_end + 3}", f"@對帳!G{re_end + 3}"], [f"@對帳!A{re_end + 4}", f"@對帳!D{re_end + 4}|p1", f"@對帳!G{re_end + 4}"],
              [f"@對帳!A{re_end + 5}", f"@對帳!B{re_end + 5}", f"@對帳!G{re_end + 5}"]]}]}

RK = wb["Risk"]
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價、匯率與折現率的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"I{inr(k)}")] for k, f in (("px", "n2"), ("px_us", "n2"), ("fx_hk", "n4"), ("rf", "p2"), ("crp", "p2"), ("cons_tp", "n2"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未取得」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：標為「未取得」的項目", "sheets": {"In": ["B", "I"], "Hist": ["A"], "PL": ["B"]}, "empty": "沒有標為未取得的項目。"}]}

cfg = {"company": "理想汽車 Li Auto", "ticker": "2015.HK", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "市值約等於淨現金的理想汽車，車輛毛利率能否回到讓本業獲利的水準；本業該不該用同業倍數計價",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：中國零售取線模型高值、份額與毛利率高）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（保守：中國零售低值、份額與毛利率低、每台收入年降較快）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
