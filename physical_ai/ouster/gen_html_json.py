# 產生 physical_ai/ouster/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/ouster/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/ouster/html.json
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

LAB = dict(mkt="命題模組：線 6 五線歸因 LiDAR 需求量（萬顆；只作對照）", shr="Ouster LiDAR 出貨占線 6 需求（只作對照）", lu="LiDAR 出貨量（千顆）", lasp="LiDAR ASP（美元／顆；含解決方案營收）",
           lid="產品：LiDAR 與解決方案（命題子列）", cam="產品：相機（StereoLabs 子列）", prod="產品營收", roy="權利金營收", rev="營收（合併）",
           chk="檢查：分部合計 − 合併營收（應為 0）", chk2="檢查：子列合計 − 產品營收（應為 0）", gr="營收年增率", cogs="營業成本", gp="毛利", gm="毛利率", pgm="產品毛利率（不含權利金）",
           ox="營業費用（GAAP，含股份支付）", op="營業利益", opm="營業利益率", oi="其他收入淨額（業外：利息收入為主）", pbt="稅前利益", tax="所得稅", ni="稅後淨利", nm="淨利率", nig="淨利年增率",
           sh="加權平均股數（百萬股）", eps="EPS（基本及稀釋，美元）", da="折舊攤銷", cx="資本支出", dwc="營運資金增加",
           fcff="FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加；FY2026 為公司自由現金流）", div="股利", fcfad="自由現金流扣股利（收支關卡用）", ncash="年末淨現金（不含新增增資；FY2026 起）")
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm); PR[s] = {k: find(P, t, h) for k, t in LAB.items()}; PR[s]["hdr"] = h + 1
B = PR["B"]
STD = list("CDEFGHIJKL")   # FY2023 … FY2032
def pl(k, s="B", c1="C", c2="L"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VL = dict(dcfr="DCF 情境價值推到 12 個月後（美元）", cu="Comparable（未調整）：同業 EV ÷ 營收中位數 × FY2028 營收 ＋ FY2027 年底淨現金（美元）", ca="Comparable（相對倍數調整後，進加權）",
          tps="各情境目標價（DCF 權重 × DCF ＋ (1 − DCF 權重) × Comparable）", tp="加權目標價（美元）", dcf="DCF 目標價（情境加權，美元）", cmp="Comparable 目標價（EV ÷ 營收，情境加權，進加權，美元）",
          cmpu="Comparable 目標價（未調整，情境加權，美元）", px="現價（In 頁 px，美元）", up="上檔空間", rt="估值評等（只看上檔空間）",
          gate="收支關卡：FY2026–FY2030 自由現金流扣股利合計（百萬美元；情境 A／B／C）", gj="入不敷出判定", rec="投資建議",
          lq="期間流動性：情境 B 最低年末淨現金（FY2026 至 FY2030，百萬美元；不含新增增資）", lqc="期間流動性：情境 C 最低年末淨現金（FY2026 至 FY2032，百萬美元；不含新增增資）",
          dist="距最近級距邊界（百分點）", bnd="翻轉目標價：升一級／降一級（美元）",
          a1="上檔三段歸因：DCF 貢獻", a2="上檔三段歸因：未調整 Comparable 貢獻", a3="上檔三段歸因：相對倍數調整貢獻", pd2="期間：持有（股價日 → 目標價時點，年）", wk="WACC／ke／g／RONIC",
          evs="現行 EV ÷ 未來 12 個月營收：Ouster", evm="同業 EV ÷ 營收中位數（4 家）", rel="現行相對倍數（Ouster ÷ 同業中位數）",
          sg1="子群中位數（純展示）：LiDAR（禾賽、速騰）", sg2="子群中位數（純展示）：感知晶片與系統（Mobileye、Ambarella）",
          ipe="隱含 EV ÷ FY2027 營收（加權目標價，情境 B 營收）", pxrev="現價隱含 EV ÷ FY2027 營收（情境 B 營收）", pe="隱含 P/E：加權目標價 ÷ 情境 B FY2030 EPS",
          cons="市場共識目標價（顯示用；賣方平均，美元；6 位，資料商頁面 2026-11-21）", pai="實體 AI 分部占合併營收：依地圖分組（線 6 感知零組件，整家）")
VR = {k: find(V, t) for k, t in VL.items()}
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")
def iv(k, f=""): return f"@In!E{inr(k)}" + (f"|{f}" if f else "")
def il(k): return f"@In!B{inr(k)}"
def nourl(sh, coord, f=""):
    v = wb[sh][coord].value
    return "（出處含網址，見 xlsx）" if isinstance(v, str) and "http" in v else f"@{sh}!{coord}" + (f"|{f}" if f else "")

DK = {k: find(D, t) for k, t in dict(ke="ke（股權成本）", e="股權市值 E（百萬美元）", dd="負債 D（借款＋租賃）", kd="稅後 kd", wacc="WACC", g="永續成長率 g（上限 3% 與 rf 取小）", ronic="RONIC",
                                       nc="淨現金（2026-09-30）＝現金部位 − 借款 − 租賃").items()}
DB = find(D, "情境 B（基準）")
DBR = {k: find(D, t, DB) for k, t in dict(pvx="明確期現值合計", tv="終值（FY2032 年底）", pvtv="終值現值", ev="企業價值 EV", stub="＋Stub 期現金流（2026 年第四季自由現金流）",
                                          eq="股權價值（百萬美元）", psv="每股價值（評價日，美元）", d12="DCF 情境價值推到 12 個月後（美元；×(1＋ke)^t − 期間股利）", tvsh="終值占 EV",
                                          alt="終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（美元，推到 12 個月後）").items()}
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
               {"type": "note", "parts": ["@README!A12"]},
               {"type": "kv", "items": [["建置快照代號", "@Sens!D2"], ["@Sens!A3", "@Sens!D3"]]}]
if oth:
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、終值替代法、翻轉條件案例", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in small(rs) if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True, summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（加權目標價、DCF 目標價、估值評等、情境 B 收支合計與投資建議）",
                    "head": ["@Sens!A7", "@Sens!B7", "@Sens!E7", "@Sens!F7", "@Sens!G7", "@Sens!H7", "@Sens!I7", "@Sens!J7", "@Sens!K7"],
                    "rowgen": {"sheet": "Sens", "rows": f"8-{s_end}", "cols": ["A", "B", "E", "F", "G", "H", "I", "J", "K"], "fmts": ["", "", "n2", "sp1", "n2", "sp1", "", "n1", ""]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n2"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [f"@Val!A{VR['dcf']}", vv("dcf", "B", "n2"), ""],
                  [f"@Val!A{VR['cmp']}", vv("cmp", "B", "n2"), ""],
                  [il("px"), iv("px", "n2"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等", vv("rt"), "；收支關卡", vv("gj"), "：情境 B 自由現金流扣股利 FY2026–FY2030 合計 ", vv("gate", "C", "n1"),
                 " 百萬美元；投資建議", vv("rec"), "。現價對應的營收倍數 ", vv("evs", "B", "n2"), " 倍，是同業中位數 ", vv("evm", "B", "n2"), " 倍的 ", vv("rel", "B", "n2"), " 倍；只看情境 A 的目標價為 ", vv("tps", "B", "n2"), " 美元。"]}

thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "營收依分部堆疊（百萬美元）與營業利益率：FY2023–FY2032（情境 B）", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.3,
     "total": pl("rev"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k), "color": c} for k, c in (("lid", "#0b7a80"), ("cam", "#6fa8dc"), ("roy", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}"], "y": pl("opm"), "axis": "r", "color": "#3b3838", "labels": True},
               {"name": [f"@PL!A{B['pgm']}"], "y": pl("pgm"), "axis": "r", "color": "#b4472f", "dash": True}],
     "caption": "堆疊＝LiDAR 與解決方案、相機與權利金（合計等於合併營收）。實線＝營業利益率、虛線＝產品毛利率（右軸）。FY2026 起為模型（情境 B）。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：LiDAR 出貨年增（情境 B ", iv("lug_B", "p0"), "）、ASP 年降幅（", iv("asd_B", "p0"), "，讀共用零組件線）、產品毛利率（", iv("pgm_B", "p0"), "）、營業費用年增（", iv("oxg_B", "p0"), "）、同業營收倍數（", vv("evm", "B", "n2"), " 倍）。"],
        "@README!A8"]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A9"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n2"), " 美元（DCF ", vv("dcf", "B", "n2"), "、Comparable ", vv("cmp", "B", "n2"), "），對現價 ", iv("px", "n2"), " 美元上檔 ", vv("up", "B", "sp1"),
         "，估值評等", vv("rt"), "、投資建議", vv("rec"), "。"],
        ["倍數落差：市場給 Ouster 的營收倍數 ", vv("evs", "B", "n2"), " 倍，是同業中位數 ", vv("evm", "B", "n2"), " 倍的 ", vv("rel", "B", "n2"),
         " 倍；結論承重在這個類比。若溢價維持，Comparable 會接近現價，但 DCF 仍低。"],
        ["獲利拐點：情境 B 營業利益 FY2025 ", f"@PL!E{B['op']}|n1", " → FY2026 ", f"@PL!F{B['op']}|n1", " → FY2028 ", f"@PL!H{B['op']}|n1", " → FY2030 ", f"@PL!J{B['op']}|n1", " 百萬美元；情境 A FY2030 為 ", f"@PL!J{PR['A']['op']}|n1", "。"],
        ["收支：情境 B FY2026–FY2030 自由現金流合計 ", vv("gate", "C", "n1"), " 百萬美元，收支關卡", vv("gj"), "；期間最低年末淨現金 ", vv("lq", "B", "n1"), "（不增資）。"],
        "@README!A6"]},
    {"type": "h3", "text": "範圍"},
    {"type": "note", "parts": ["@README!A7"]}]}

valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "四個目標價與現價（美元；豎線＝現價）", "fmt": "n2",
     "items": [{"label": f"@Val!A{VR['dcf']}", "value": vv("dcf"), "series": 1}, {"label": f"@Val!A{VR['cmp']}", "value": vv("cmp"), "series": 2},
               {"label": f"@Val!A{VR['tp']}", "value": vv("tp"), "series": 0}, {"label": f"@Val!A{VR['cons']}", "value": vv("cons"), "series": 3}],
     "ref": {"label": il("px"), "value": iv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "note", "parts": ["@README!A5"]},
    {"type": "note", "parts": ["@README!A12"]},
    {"type": "note", "parts": ["@README!A10"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("dcf", "n2"), ("cmp", "n2"), ("cmpu", "n2"), ("tp", "n2"), ("cons", "n2"), ("px", "n2"), ("up", "sp1"), ("rt", ""), ("gj", ""), ("rec", ""), ("lq", "n1"), ("lqc", "n1"), ("dist", "n1"), ("bnd", ""))]},
    {"type": "table", "caption": "情境目標價（美元）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3", "@Val!E3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['dcfr']}-{VR['tps']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "n2", "n2", "n2"]}},
    {"type": "table", "caption": "收支關卡（百萬美元）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3"],
     "rows": [[f"@Val!A{VR['gate']}", vv("gate", "B", "n1"), vv("gate", "C", "n1"), vv("gate", "D", "n1")]]},
    {"type": "h3", "text": "DCF 折現率"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "DCF 彙總（百萬美元；每股為美元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("ev", "n1"), ("eq", "n1"), ("d12", "n2"), ("tvsh", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：DCF 其他項目與折現率組成", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n1"), ("tv", "n1"), ("pvtv", "n1"), ("stub", "n1"), ("psv", "n2"), ("alt", "n2"))]
             + [[il(k), iv(k, f), "", ""] for k, f in (("rf", "p2"), ("beta", "n2"), ("erp", "p1"), ("crp", "p2"), ("sh_v", "n1"))]
             + [[f"@DCF!A{DK['nc']}", f"@DCF!B{DK['nc']}|n1", "", ""], [f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n1", "", ""], [f"@DCF!A{DK['dd']}", f"@DCF!B{DK['dd']}|n1", "", ""]]},
    {"type": "table", "caption": "上檔三段歸因與倍數", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("pd2", "n2"), ("evs", "n2"), ("evm", "n2"), ("rel", "n2"), ("sg1", "n2"), ("sg2", "n2"), ("ipe", "n2"), ("pxrev", "n2"), ("pe", "n1"), ("wk", ""), ("pai", "p0"))]},
    {"type": "table", "collapse": True, "summary": "展開：同業 EV ÷ 營收", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!I3"],
     "rows": [[il(k), iv(k, "n2"), f"@In!G{inr(k)}|tag", nourl("In", f"I{inr(k)}")] for k in ("ev_mbly", "ev_amba", "ev_hsai", "ev_rs", "ev_med", "ev_self")]},
    {"type": "table", "collapse": True, "summary": "展開：權重與目標價規則輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("w_dcf", "p0"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"), ("rel_k", "n2"), ("t_tgt", "n2"), ("tp_cons", "n2"))]}]}

rv0 = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型未建反向 DCF 頁；以整本重算的反解代替：單獨調整一個承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。"]},
    {"type": "kv", "items": [[f"@Val!A{VR['pxrev']}", vv("pxrev", "B", "n2")], [f"@Val!A{VR['evm']}", vv("evm", "B", "n2")]]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{rv0}" for c in "ACDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{rv0 + 1}-{RC.max_row}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n3", "n3", ""]}}]}

def prow(lab, k, f): return [lab] + [f"@PL!{c}{B[k]}|{f}" for c in STD]
pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "營收（百萬美元）× 情境 A／B／C 與營業利益率（情境 B）：FY2023–FY2032", "x": f"@PL!C{B['hdr']}:L{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境營收；折線＝情境 B 營業利益率（右軸）。FY2023–FY2025 為實績（三情境相同），分化從 FY2026 的第四季指引開始。"},
    {"type": "note", "parts": ["會計口徑：US GAAP（公司法定財報準則），即 GAAP 口徑；公司另揭露 Non-GAAP（加回股份支付、攤銷與一次性費用），本表不用，因 DCF 與評價都以法定口徑計、股份支付視為成本。業外以利息收入為主。"]},
    {"type": "table", "caption": "標準損益表（US GAAP 口徑；百萬美元，EPS 為美元）：FY2023–FY2025 實績、FY2026 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [prow(f"@PL!A{B['rev']}", "rev", "n1"), prow(f"@PL!A{B['gr']}", "gr", "p1"), prow(f"@PL!A{B['cogs']}", "cogs", "n1"), prow(f"@PL!A{B['gp']}", "gp", "n1"),
              prow(f"@PL!A{B['gm']}", "gm", "p1"), prow(f"@PL!A{B['ox']}", "ox", "n1"), prow(f"@PL!A{B['op']}", "op", "n1"), prow(f"@PL!A{B['opm']}", "opm", "p1"),
              prow(f"@PL!A{B['oi']}", "oi", "n1"), prow(f"@PL!A{B['pbt']}", "pbt", "n1"), prow(f"@PL!A{B['tax']}", "tax", "n1"), prow(f"@PL!A{B['ni']}", "ni", "n1"),
              prow(f"@PL!A{B['nm']}", "nm", "p1"), prow(f"@PL!A{B['eps']}", "eps", "n2"), prow(f"@PL!A{B['nig']}", "nig", "p1")]},
    {"type": "table", "caption": "比率區（情境 B）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [prow(f"@PL!A{B[k]}", k, "p1") for k in ("gr", "gm", "opm", "nm", "nig")]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:L{B['hdr']}",
     "metrics": [{"name": "營收（百萬美元）", "fmt": "n1", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（百萬美元）", "fmt": "n1", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "營業利益率", "fmt": "p1", "rows": {s: pl("opm", s, "F") for s in "ABC"}},
                 {"name": "EPS（美元）", "fmt": "n2", "chart": True, "rows": {s: pl("eps", s, "F") for s in "ABC"}},
                 {"name": "自由現金流扣股利（百萬美元；收支關卡用）", "fmt": "n1", "rows": {s: pl("fcfad", s, "F") for s in "ABC"}},
                 {"name": "年末淨現金（百萬美元；不含新增增資）", "fmt": "n1", "chart": True, "rows": {s: pl("ncash", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流（百萬美元）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD[3:]],
     "rowgen": {"sheet": "PL", "rows": f"{B['da']}-{B['ncash']}", "cols": ["A"] + STD[3:], "fmts": [""] + ["n1"] * len(STD[3:])}}]}

def scn_row(f, fm): return [f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"]
def rng_rows(items): return [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in items]
F1 = STD[3:]
drivers = {"id": "drivers", "title": "驅動因子：LiDAR 出貨 × ASP；相機；權利金 → 營收", "blocks": [
    {"type": "theme", "title": "LiDAR 出貨量（千顆）與 ASP（美元／顆，右軸）：FY2025–FY2032（情境 B）", "x": f"@PL!E{B['hdr']}:L{B['hdr']}", "fmt": "n1", "fmt_r": "n0", "stack": False, "pad": 1.3,
     "bars": [{"name": [f"@PL!A{B['lu']}"], "y": pl("lu", "B", "E"), "color": "#0b7a80"}],
     "lines": [{"name": [f"@PL!A{B['lasp']}"], "y": pl("lasp", "B", "E"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "長條＝情境 B 的 LiDAR 出貨量；折線＝ASP（右軸；FY2025、FY2026 為營收 ÷ 出貨的推導值，FY2027 起依共用零組件線的年降幅遞減）。"},
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [scn_row(f, fm) for f, fm in (("rev_q4", "n1"), ("lug", "p0"), ("asd", "p0"), ("cmg", "p0"), ("pgm", "p0"), ("oxg", "p0"),
                                           ("ldem_fy26", "n0"), ("ldem_fy28", "n0"), ("ldem_fy30", "n0"), ("ldem_fy32", "n0"))]},
    {"type": "table", "caption": "分部營收推導（情境 B；百萬美元）：出貨 × ASP＝LiDAR；加相機＝產品；加權利金＝合併營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in F1],
     "rowgen": {"sheet": "PL", "rows": f"{B['mkt']}-{B['gr']}", "cols": ["A"] + F1, "fmts": [""] + ["n1"] * len(F1),
                "row_fmt": {str(B["gr"]): {c: "p1" for c in F1}, str(B["shr"]): {c: "p2" for c in F1}, str(B["mkt"]): {c: "n0" for c in F1}, str(B["lasp"]): {c: "n0" for c in F1}}}},
    {"type": "table", "caption": "毛利與費用推導（情境 B；百萬美元）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in F1],
     "rowgen": {"sheet": "PL", "rows": f"{B['cogs']}-{B['opm']}", "cols": ["A"] + F1, "fmts": [""] + ["n1"] * len(F1),
                "row_fmt": {str(B["gm"]): {c: "p1" for c in F1}, str(B["pgm"]): {c: "p1" for c in F1}, str(B["opm"]): {c: "p1" for c in F1}}}},
    {"type": "h3", "text": "一、LiDAR 與解決方案（出貨量與 ASP）"},
    {"type": "table", "caption": "有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": rng_rows((("rev_q4_B", "n1"), ("lu_fy26", "n1"), ("lug_B", "p0"), ("fade_lu", "n2"), ("asd_B", "p0")))},
    {"type": "h3", "text": "二、相機與權利金"},
    {"type": "table", "caption": "有敏感度區間的參數", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": rng_rows((("cam_fy26", "n1"), ("cmg_B", "p0"), ("fade_cm", "n2"), ("roy_q4", "n1"), ("roy_lt", "n1")))},
    {"type": "h3", "text": "三、毛利與費用"},
    {"type": "table", "caption": "有敏感度區間的參數", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": rng_rows((("pgm_q4", "p1"), ("pgm_B", "p0"), ("pgm_adj", "p1"), ("ox_q4", "n1"), ("oxg_B", "p0"), ("oxg_adj", "p1"), ("oi_q4", "n1"), ("int_r", "p1"), ("tax_w", "p0")))},
    {"type": "h3", "text": "四、全公司（現金流、折現、評價）"},
    {"type": "table", "caption": "有敏感度區間的參數", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": rng_rows((("fcf_q4", "n1"), ("fc_da", "p1"), ("fc_cx", "p1"), ("fc_wc", "p0"), ("beta", "n2"), ("erp", "p1"), ("g_cap", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1"), ("sh_v", "n1"),
                       ("ev_med", "n2"), ("rel_k", "n2"), ("w_dcf", "p0")))},
    {"type": "table", "collapse": True, "summary": "展開：固定輸入（實績、換算值）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag"] for k, f in (("sh_fy26", "n1"), ("pay_r", "p0"), ("cash_v", "n1"), ("debt_v", "n1"), ("lease_v", "n1"), ("fcf_9m", "n1"), ("rf", "p2"), ("crp", "p2"), ("kd", "p2"), ("lmkt_fy30", "n0"))]}]}

q_end = find(Q, "產品毛利率（推導＝(毛利 − 權利金) ÷ 產品營收）")
recon = {"id": "recon", "title": "對帳：公司指引、長期框架、實績、市場共識與線層級變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{find(RC, '2026 前九個月自由現金流 vs 增資淨額')}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "n2", "n2", ""],
                "row_fmt": {str(find(RC, t, exact=False)): {c: ("p2" if "占線" in t or "÷ 線" in t else "p1") for c in "BCD"} for t in ("FY2027 營收年增", "FY2027 產品毛利率", "FY2027 營業費用年增", "FY2026 營業費用年增", "FY2030 LiDAR 出貨占線", "FY2030 LiDAR 與解決方案營收", "LiDAR ASP 年降幅")}}},
    {"type": "table", "caption": "季度損益對帳（百萬美元）", "head": [f"@Q!{c}2" for c in "ABCDEF"],
     "rowgen": {"sheet": "Q", "rows": f"3-{q_end}", "cols": list("ABCDEF"), "fmts": [""] + ["n3"] * 5, "row_fmt": {str(q_end): {c: "p1" for c in "BCDEF"}}}},
    {"type": "table", "collapse": True, "summary": "展開：線層級變數對帳（共用零組件線）", "head": [f"@對帳!{c}2" for c in "ABCDGI"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{RE.max_row}", "cols": ["A", "B", "C", "D", "G", "I"], "fmts": ["", "", "", "", "tag", ""]}}]}

status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D2"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價與折現率的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!H3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"H{inr(k)}"), nourl("In", f"I{inr(k)}")] for k, f in (("px", "n2"), ("rf", "p2"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, RK.max_row + 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未取得」「未找到」清單"},
    {"type": "scan", "needle": "未取得", "collapse": True, "summary": "展開：標為「未取得」的項目", "sheets": {"Risk": ["C"], "對帳": ["A", "C"], "README": ["A"], "PL": ["C", "D", "E"]}, "empty": "沒有標為未取得的項目。"},
    {"type": "scan", "needle": "未揭露", "collapse": True, "summary": "展開：標為「未揭露」的項目", "sheets": {"Risk": ["C"], "README": ["A"], "Hist": ["F"]}, "empty": "沒有標為未揭露的項目。"}]}

cfg = {"company": "Ouster", "ticker": "OUST", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "LiDAR 出貨成長能否快過單價下滑，並讓營收增速遠高於營業費用增速、使 GAAP 虧損收斂；現價對應的營收倍數遠高於同業，市場預付了多少成長",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：出貨高成長、單價降幅小、費用年增貼近公司框架下緣）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（保守：出貨低成長、單價降幅大、費用年增高）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
