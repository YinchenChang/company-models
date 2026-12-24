# 產生 physical_ai/baidu/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；模型改版移列後重跑本檔即可。設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/baidu/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/baidu/html.json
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

LAB = dict(oms="線上行銷營收", oth="其他：AI 雲與其他（不含 Apollo Go）", apo="其他：Apollo Go（命題模組）", gb="百度通用業務營收", iq="愛奇藝營收", elim="分部間沖銷",
           rev="營收", chk1="檢查：通用業務子列合計 − 通用業務（應為 0）", chk2="檢查：分部合計 − 合併營收（應為 0）", gr="營收年增率", apsh="Apollo Go 占營收",
           fl="Apollo Go 期末等效車隊（台）", fla="Apollo Go 平均等效車隊（台）", pmd="每車每日付費英里（英里）", mi="年付費英里（百萬英里）", prc="每付費英里價格（US$）",
           opx="每付費英里單位營運成本（US$）", apcost="Apollo Go 營運成本（付費英里 × 單位營運成本 × 線匯率）", aprd="Apollo Go 研發分攤",
           apop="Apollo Go 營業利益（模型推算；未揭露）", cogs="營業成本", gp="毛利", gm="毛利率", opex="營業費用合計",
           gbxop="通用業務（不含 Apollo Go）營業利益", gbxm="通用業務（不含 Apollo Go）營業利益率", gbop="百度通用業務營業利益", iqop="愛奇藝營業利益",
           op="營業利益", opm="營業利益率", nonop="業外收支（利息、匯兌、權益法、其他）", pbt="稅前利益", tax="所得稅", nit="淨利（含少數股東）", nci="少數股東損益",
           ni="歸屬百度淨利", nim="淨利率", nig="淨利年增率", sh="稀釋加權股數（百萬股）", eps="EPS（人民幣／ADS）", epsu="EPS（美元／ADS；現價日匯率）",
           nopat="NOPAT（營業利益為正時 ×(1 − 稅率)）", da="折舊攤銷（資本支出五年平均攤提；推算）", cx="資本支出", apcx="其中：Apollo Go 車輛資本支出",
           dwc="營運資金增加", fcff="FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", div="股利", fcfad="自由現金流扣股利（收支關卡用）",
           nc="期末淨現金（現金與定存 − 有息負債 − 租賃；未計買回）", apf="Apollo Go 分部 FCFF（稅後營業利益 − 車輛資本支出）")
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = dict(hdr=h + 1, **{k: find(P, t, h) for k, t in LAB.items()})
B = PR["B"]
STD = list("CDEFGHIJ")          # PL：C＝FY2023 … J＝FY2030（標準損益表 3＋5 年）
FCS = list("FGHIJKLMNO")        # FY2026 起
def pl(k, s="B", c1="C", c2="O"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VT = dict(core="本業：通用業務（不含 Apollo Go）EV（倍數 × FY2028 營業利益，RMB m）", iq="愛奇藝 EV（EV／營收 × FY2027 營收，RMB m）",
          apo="實體 AI：Apollo Go 分部 DCF（目標時點，RMB m）", lti="長期投資（帳面值 × 計入比例，RMB m）", gross="分部與投資合計（RMB m）",
          hd="− 控股折價（RMB m）", nct="＋目標時點淨現金（FY2027 年底，RMB m）", nci="− 少數股東權益（帳面值，RMB m）", eq="股權價值（RMB m）",
          ads="ADS 數（百萬；評價日股數 ÷ 8）", tps="各情境目標價（分部加總每 ADS，美元）", apps="其中：實體 AI 分部（Apollo Go）每 ADS（美元）",
          cmps="其中：其他（本業、愛奇藝、昆崙芯、投資、淨現金、少數股東）每 ADS（美元）",
          tp="加權目標價（美元／ADS；分部加總）", dcf="實體 AI 分部 DCF 每 ADS（情境加權）",
          cmp="倍數與資產負債項目每 ADS（情境加權；本業與愛奇藝倍數、昆崙芯、長期投資、淨現金、少數股東）", px="現價（In 頁 px）", up="上檔空間",
          rt="估值評等（只看上檔空間）", gate="收支關卡：FY2026–FY2030 FCFF 扣股利合計（RMB m；情境 A／B／C）", gj="入不敷出判定", rec="投資建議",
          dist="距最近級距邊界（百分點）", bnd="翻轉目標價：升一級／降一級", segh="分部表（情境 B；占總價值＝÷ 股權價值）",
          apsw="實體 AI 分部價值從情境 C 到情境 A 的每 ADS 變動（美元）", aprev="實體 AI 分部占營收 FY2026（模型推算）", aprev30="實體 AI 分部占營收 FY2030（情境 B）",
          apval="實體 AI 分部占股權價值（情境 B）", coreval="本業占股權價值（情境 B）", ncval="淨現金占股權價值（情境 B）",
          apop30="Apollo Go 營業利益 FY2030（RMB m；情境 A／B／C）", fl30="Apollo Go 期末等效車隊 FY2030（台；情境 A／B／C）",
          gpm30="Apollo Go 每付費英里毛利 FY2030（US$；價格 − 單位營運成本；情境 A／B／C）",
          a1="上檔歸因：實體 AI 分部（Apollo Go）貢獻", a2="上檔歸因：本業與其他（未調整倍數）貢獻", a3="上檔歸因：相對倍數調整貢獻",
          cash="現價隱含：每 ADS 淨現金（2026-09-30 淨現金 ÷ ADS ÷ 匯率，美元）", mkt="現價隱含：營運分部與投資的價值（市值 − 淨現金 ＋ 少數股東，RMB m）",
          impm="現價隱含：本業 EV／EBIT（假設愛奇藝、Apollo Go、昆崙芯、長期投資照情境 B）", pd2="期間：持有（股價日 → 目標價時點，年）",
          wk="集團 WACC／ke／Apollo Go 折現率／g", kl="昆崙芯持股（100% 股權價值 × 持股比例，RMB m）", dx="對照（不進目標價）：整體 DCF 每 ADS（美元；情境 A／B／C）", dxs="對照：整體 DCF 對現價", dxd="對照：分部加總目標價 ÷ 整體 DCF − 1", pe="隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS（美元）", pe0="現行前瞻 P/E：現價 ÷ 情境 B FY2027 EPS（美元）")
VR = {k: find(V, t) for k, t in VT.items()}
SEG0 = VR["segh"] + 2; SEG1 = find(V, "分部表：股權價值合計")
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")
def iv(k, f=""): return f"@In!E{inr(k)}" + (f"|{f}" if f else "")
def il(k): return f"@In!B{inr(k)}"
def nourl(sh, coord, f=""):
    v = wb[sh][coord].value
    return "（出處含網址，見 xlsx）" if isinstance(v, str) and "http" in v else f"@{sh}!{coord}" + (f"|{f}" if f else "")

DK = {k: find(D, t) for k, t in dict(ke="ke（股權成本）", e="股權市值 E（RMB m）", dd="負債 D（有息負債＋租賃）", kd="稅後 kd", wacc="集團 WACC",
                                       ra="Apollo Go 折現率（集團 WACC＋分部溢酬）", g="永續成長率 g＝MIN(g_cap, rf)", ronic="RONIC").items()}
DB = find(D, "情境 B（基準）")
DBR = {k: find(D, t, DB) for k, t in dict(pvx="明確期現值合計", tv="終值（FY2035 年底；下限 0）", pvtv="終值現值", v0="Apollo Go 分部價值（評價日，RMB m）",
                                          v12="Apollo Go 分部價值推到目標時點（×(1＋r)^t − FY2027 FCFF，RMB m）", ps="每 ADS（美元；目標時點）",
                                          alt="終值替代法：FCFF(FY2035)×(1＋g)÷(r − g)（下限 0）的分部價值（目標時點，RMB m）", flag="終值自洽檢查（DCF 標準規格第 4 節：FY2035 營業利益須為正）").items()}
DA, DC = find(D, "情境 A（樂觀）"), find(D, "情境 C（保守）")
def dsc(k):
    t = D.cell(DBR[k], 1).value
    return [f"@DCF!B{find(D, t, DA)}", f"@DCF!B{DBR[k]}", f"@DCF!B{find(D, t, DC)}"]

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
               {"type": "note", "parts": ["讀法：結果最敏感的是本業倍數、通用業務利益率與線上行銷下滑速度，其次是控股折價與長期投資計入比例；Apollo Go 的參數（車隊、價格、成本）對加權目標價的影響都很小。"]},
               {"type": "kv", "items": [["@Sens!A6", "@Sens!D6|n2"], ["模型狀態", "@Sens!D7"], ["build_id", "@Sens!D3"]]}]
if oth:
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、集團 WACC 九個百分點、終值替代法", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in small(rs) if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True,
                                summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（加權目標價、實體 AI 分部每 ADS、情境 B 收支關卡與估值評等）",
                    "head": [f"@Sens!{c}{SH}" for c in "ABDEFGH"],
                    "rowgen": {"sheet": "Sens", "rows": f"{SH + 1}-{s_end}", "cols": ["A", "B", "D", "E", "F", "G", "H"], "fmts": ["", "", "n2", "sp1", "n2", "n0", ""]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n2"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [f"@Val!A{VR['dcf']}", vv("dcf", "B", "n2"), ""],
                  [f"@Val!A{VR['cmp']}", vv("cmp", "B", "n2"), ""],
                  [il("px"), iv("px", "n2"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等", vv("rt"), "，收支關卡", vv("gj"), "。評等主要由本業倍數與淨現金決定，實體 AI 分部（Apollo Go）占股權價值 ", vv("apval", "B", "p1"),
                 "，不反映 Robotaxi 前景；距評等邊界 ", vv("dist", "B", "n1"), " 個百分點。"]}

thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "營收依官方分部與子列堆疊（百萬人民幣）與 Apollo Go 占營收：FY2026–FY2035（情境 B）", "x": f"@PL!F{B['hdr']}:O{B['hdr']}", "fmt": "n0", "fmt_r": "p2", "stack": True, "pad": 1.3,
     "total": pl("gb", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("oms", "#6fa8dc"), ("oth", "#0b7a80"), ("apo", "#c29a2b"))],
     "lines": [{"name": [f"@PL!A{B['apsh']}"], "y": pl("apsh", "B", "F"), "axis": "r", "color": "#b4472f", "labels": True}],
     "caption": "堆疊＝百度通用業務的三條子列（合計等於通用業務營收；愛奇藝另見損益章）；折線＝Apollo Go 占合併營收（右軸）。FY2026 為前三季實績加第四季假設；FY2027 起為模型。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：本業 EV／EBIT 倍數（情境 B ", iv("mult_B", "n1"), " 倍，四家中國網路同業中位數）、線上行銷 FY2027 年增 ", iv("goms_B", "p0"), "、其他營收（不含 Apollo Go）FY2027 年增 ",
         iv("goth_B", "p0"), "；Apollo Go 讀Robotaxi 線模型 中國基準。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A4"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n2"), " 美元，對現價 ", iv("px", "n2"), " 美元上檔 ", vv("up", "B", "sp1"), "；估值評等", vv("rt"), "、投資建議", vv("rec"),
         "。情境 A／B／C 目標價 ", vv("tps", "B", "n2"), "／", vv("tps", "C", "n2"), "／", vv("tps", "D", "n2"), "。"],
        ["市場定價：每 ADS 淨現金 ", vv("cash", "B", "n2"), " 美元，接近現價；其他項目照情境 B 時，現價隱含本業 EV／EBIT ", vv("impm", "B", "n1"), " 倍。"],
        "@README!A6",
        ["Apollo Go（情境 B）：FY2030 等效車隊 ", vv("fl30", "C", "n0"), " 台、每付費英里毛利 ", vv("gpm30", "C", "n3"), " 美元、營業利益 ", vv("apop30", "C", "n0"), " 百萬元。"],
        "@README!A7"]},
    {"type": "h3", "text": "範圍"},
    {"type": "note", "parts": ["@README!A8"]}]}

valuation = {"id": "valuation", "title": "估值（分部加總）", "blocks": [
    {"type": "bars", "title": "目標價與現價（美元／ADS；豎線＝現價）", "fmt": "n2",
     "items": [{"label": ["情境 A：", f"@Val!A{VR['tps']}"], "value": vv("tps", "B"), "series": 1}, {"label": ["情境 B：", f"@Val!A{VR['tps']}"], "value": vv("tps", "C"), "series": 1},
               {"label": ["情境 C：", f"@Val!A{VR['tps']}"], "value": vv("tps", "D"), "series": 2},
               {"label": f"@Val!A{VR['tp']}", "value": vv("tp"), "series": 0}, {"label": il("cons_tp"), "value": iv("cons_tp"), "series": 1}],
     "ref": {"label": il("px"), "value": iv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("tp", "n2"), ("dcf", "n2"), ("cmp", "n2"), ("px", "n2"), ("up", "sp1"), ("rt", ""), ("gj", ""), ("rec", ""), ("dist", "n1"), ("bnd", ""))]},
    {"type": "table", "caption": "分部表（情境 B）", "head": [f"@Val!{c}{VR['segh'] + 1}" for c in "ABCDEF"],
     "rowgen": {"sheet": "Val", "rows": f"{SEG0}-{SEG1}", "cols": ["A", "B", "C", "D", "E", "F"], "fmts": ["", "n0", "n2", "p1", "", ""]}},
    {"type": "table", "caption": "分部加總：三情境（百萬人民幣；每 ADS 為美元）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3", "@Val!E3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['core']}-{VR['cmps']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n0", "n0", "n0", "n0"],
                "row_fmt": {str(VR[k]): {c: "n2" for c in "BCDE"} for k in ("tps", "apps", "cmps", "ads")}}},
    {"type": "table", "caption": "實體 AI 占比與 Apollo Go（情境 A／B／C）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@Val!A{VR[k]}"] + [f"@Val!{c}{VR[k]}|{f}" for c in "BCD"] for k, f in (("gate", "n0"), ("dx", "n2"), ("apop30", "n0"), ("fl30", "n0"), ("gpm30", "n3"))]
             + [[f"@Val!A{VR[k]}", vv(k, "B", f), "", ""] for k, f in (("aprev", "p2"), ("aprev30", "p2"), ("apval", "p1"), ("coreval", "p1"), ("ncval", "p1"), ("apsw", "n2"))]},
    {"type": "h3", "text": "折現率（Apollo Go 分部 DCF 使用）"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ra']}", f"@DCF!B{DK['ra']}|p2"], [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "Apollo Go 分部 DCF 彙總（百萬人民幣；每 ADS 為美元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvx", "n0"), ("tv", "n0"), ("v0", "n0"), ("v12", "n0"), ("ps", "n2"), ("flag", ""))]},
    {"type": "table", "collapse": True, "summary": "展開：DCF 其他項目與折現率組成", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{DBR[k]}"] + [c + "|" + f for c in dsc(k)] for k, f in (("pvtv", "n0"), ("alt", "n0"))]
             + [[il(k), iv(k, f), "", ""] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("ap_prem", "p1"), ("sh_v", "n0"), ("cash_v", "n0"), ("debt_v", "n0"), ("lease_v", "n0"), ("lti_v", "n0"), ("mi_v", "n0"))]
             + [[f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n0", "", ""], [f"@DCF!A{DK['dd']}", f"@DCF!B{DK['dd']}|n0", "", ""]]},
    {"type": "table", "caption": "上檔歸因與隱含倍數", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("dxs", "sp1"), ("dxd", "sp1"), ("cash", "n2"), ("mkt", "n0"), ("impm", "n2"), ("pd2", "n2"), ("pe", "n1"), ("pe0", "n1"), ("wk", ""))]},
    {"type": "table", "collapse": True, "summary": "展開：同業參考倍數（報價日未取得，只作對照，不進模型）", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!I3"],
     "rows": [[il(k), iv(k, "n1"), f"@In!G{inr(k)}|tag", nourl("In", f"I{inr(k)}")] for k in ("pe_tcehy", "pe_baba", "pe_ntes", "pe_jd", "pe_kuai", "pe_bidu", "pe_med", "iq_mcap")]},
    {"type": "table", "collapse": True, "summary": "展開：倍數、折價與權重輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in
              (("mult_A", "n1"), ("mult_B", "n1"), ("mult_C", "n1"), ("evsq_B", "n2"), ("hd", "p0"), ("lti_k", "p0"), ("lease_v", "n0"), ("rel_k", "n2"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"))]}]}

RVH = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型以分部加總估值，未建集團反向 DCF 頁；以整本重算的反解代替：單獨調整一個情境 B 的承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RVH}" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RVH + 1}-{RC.max_row}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "", "n3", "n2", ""]}}]}

pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "營收（百萬人民幣）× 情境 A／B／C 與營業利益率（情境 B）：FY2026–FY2035", "x": f"@PL!F{B['hdr']}:O{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s, "F"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境營收；折線＝情境 B 營業利益率（右軸）。FY2026 三情境相同，分化從 FY2027 開始。"},
    {"type": "note", "parts": ["會計口徑：US GAAP（公司法定財報準則，人民幣）。本表為 GAAP 口徑，股權報酬留在費用內（Non-GAAP 調整未採用）。FY2025 營業虧損主要來自長期資產減損。預測期營業費用＝毛利 − 營業利益（由分部利益率推得），不再拆管銷與研發。"]},
    {"type": "table", "caption": "標準損益表（US GAAP；百萬人民幣，EPS 為每 ADS）：FY2023–FY2025 實績、FY2026 前三季實績加第四季假設、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|{f}" for c in STD] for k, f in
              (("gb", "n0"), ("iq", "n0"), ("elim", "n0"), ("rev", "n0"), ("gr", "p1"), ("cogs", "n0"), ("gp", "n0"), ("gm", "p1"), ("opex", "n0"),
               ("op", "n0"), ("opm", "p1"), ("nonop", "n0"), ("pbt", "n0"), ("tax", "n0"), ("nit", "n0"), ("nci", "n0"), ("ni", "n0"), ("nim", "p1"), ("nig", "p1"),
               ("sh", "n0"), ("eps", "n2"), ("epsu", "n2"))]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:O{B['hdr']}",
     "metrics": [{"name": "營收（百萬人民幣）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（百萬人民幣）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "營業利益率", "fmt": "p1", "rows": {s: pl("opm", s, "F") for s in "ABC"}},
                 {"name": "EPS（美元／ADS）", "fmt": "n2", "chart": True, "rows": {s: pl("epsu", s, "F") for s in "ABC"}},
                 {"name": "期末淨現金（百萬人民幣）", "fmt": "n0", "chart": True, "rows": {s: pl("nc", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流與淨現金（百萬人民幣）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in FCS],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|n0" for c in FCS] for k in ("nopat", "da", "cx", "apcx", "dwc", "fcff", "div", "fcfad", "nc")]}]}

drivers = {"id": "drivers", "title": "驅動因子：本業三條子列與 Apollo Go 命題模組", "blocks": [
    {"type": "theme", "title": "Apollo Go 每付費英里經濟（美元，情境 B）與期末等效車隊：FY2026–FY2035", "x": f"@PL!F{B['hdr']}:O{B['hdr']}", "fmt": "n3", "fmt_r": "n0", "stack": False, "pad": 1.3,
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("prc", "#0b7a80"), ("opx", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['fl']}"], "y": pl("fl", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "長條＝每付費英里價格與單位營運成本（讀Robotaxi 線模型 中國基準，再乘情境乘數）；折線＝期末等效車隊（右軸；由公司揭露的行駛里程與線的稼動率換算，不是公司揭露的車隊）。"},
    {"type": "note", "parts": [f"@PL!A{find(P, 'PL — ', exact=False)}"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"]
              for f, fm in (("goms", "p0"), ("gomsm", "p0"), ("gomsl", "p0"), ("goth", "p0"), ("gothm", "p0"), ("gothl", "p0"), ("giq", "p0"), ("mdl", "sp1"), ("iqm", "p0"),
                            ("cxn", "p0"), ("mult", "n1"), ("evsq", "n2"), ("fgn", "p0"), ("fg", "p0"), ("fglt", "p0"), ("um", "n2"), ("pm", "n2"), ("om", "n2"))]},
    {"type": "table", "caption": "分部推導（情境 B）：三條子列 → 通用業務 → 兩個官方分部 → 營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in FCS],
     "rowgen": {"sheet": "PL", "rows": f"{B['oms']}-{B['apsh']}", "cols": ["A"] + FCS, "fmts": [""] + ["n0"] * len(FCS),
                "row_fmt": {str(B["gr"]): {c: "p1" for c in FCS}, str(B["apsh"]): {c: "p2" for c in FCS}}}},
    {"type": "table", "caption": "Apollo Go 命題模組推導（情境 B）：等效車隊 → 付費英里 → 營收與成本 → 營業利益", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in FCS],
     "rowgen": {"sheet": "PL", "rows": f"{B['fl']}-{B['apop']}", "cols": ["A"] + FCS, "fmts": [""] + ["n0"] * len(FCS),
                "row_fmt": {str(B[k]): {c: "n3" for c in FCS} for k in ("prc", "opx")}}},
    {"type": "h3", "text": "一、本業：線上行銷與其他（AI 雲等）"},
    {"type": "table", "caption": "有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in
              (("goms_B", "p0"), ("gomsm_B", "p0"), ("gomsl_B", "p0"), ("gbm_q4", "p1"), ("gbm_run", "p1"), ("kl_v_B", "n0"), ("goth_B", "p0"), ("gothm_B", "p0"), ("gothl_B", "p0"), ("mdl_B", "sp1"), ("mult_B", "n1"), ("cxn_B", "p0"), ("cx_lt", "p0"))]},
    {"type": "h3", "text": "二、愛奇藝"},
    {"type": "table", "caption": "有敏感度區間的參數", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in (("giq_B", "p0"), ("iqm_B", "p0"), ("evsq_B", "n2"))]},
    {"type": "h3", "text": "三、實體 AI：Apollo Go"},
    {"type": "table", "caption": "有敏感度區間的參數", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in
              (("ak_fy26", "n0"), ("fgn_B", "p0"), ("fg_B", "p0"), ("fglt_B", "p0"), ("um_B", "n2"), ("pm_B", "n2"), ("om_B", "n2"), ("ap_rd", "n0"), ("ap_rdg", "p0"), ("own_r", "p0"), ("veh_life", "n1"), ("ap_prem", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：讀自Robotaxi 線模型 的每英里輸入（固定輸入）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag"] for k, f in
              [(f"pmd_fy{y}", "n0") for y in (26, 28, 30, 32)] + [(f"prc_fy{y}", "n3") for y in (26, 28, 30, 32)] + [(f"opx_fy{y}", "n3") for y in range(26, 33)]
              + [(f"vehc_fy{y}", "n0") for y in (26, 28, 30, 32)] + [("paid_fy26", "p0"), ("fx_ln", "n2"), ("fl_fy26", "n0"), ("ak_q3", "n0")]]},
    {"type": "h3", "text": "四、全公司（現金流、折現、估值）"},
    {"type": "table", "caption": "有敏感度區間的參數", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in
              (("g_anc", "p0"), ("cx_q4", "n0"), ("fc_wc", "p0"), ("tax_w", "p0"), ("yld", "p1"), ("eqo", "n0"), ("div_r", "p0"), ("div_fy26", "n0"), ("dil_g", "p1"),
               ("ltd_k", "n2"), ("lti_k", "p0"), ("hd", "p0"), ("beta", "n3"), ("erp", "p1"), ("crp", "p1"), ("g_cap", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1"))]},
    {"type": "table", "collapse": True, "summary": "展開：FY2026 錨點（固定輸入）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag"] for k, f in (("oms_q4", "n0"), ("oth_q4", "n0"), ("iq_q4", "n0"), ("gm_fy26", "p1"), ("gbm_fy26", "p1"), ("iqm_fy26", "p1"),
                                                                    ("tx_fy26", "p1"), ("non_q4", "n0"), ("sh_fy26", "n0"), ("el_r", "p2"), ("iq_own", "p1"))]}]}

Q = wb["Q"]; RE = wb["對帳"]
recon = {"id": "recon", "title": "對帳：共識、季度分部與Robotaxi 線模型 變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{find(RC, '加權目標價 vs 賣方平均目標價（US$）')}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "n2", "n2", ""]}},
    {"type": "table", "caption": "季度分部營收（百萬人民幣）與分部對帳", "head": [f"@Q!{c}2" for c in "ABCDEF"],
     "rowgen": {"sheet": "Q", "rows": "3-13", "cols": list("ABCDEF"), "fmts": [""] + ["n0"] * 5, "row_fmt": {"13": {c: "p1" for c in "BCDEF"}}}},
    {"type": "table", "caption": "實體 AI 占比摘要（對帳頁）", "head": ["項目", "數值"],
     "rows": [[f"@對帳!A{r}", f"@對帳!C{r}|{'n2' if '美元' in RE.cell(r, 1).value else 'p2'}"] for r in range(find(RE, "實體 AI 占比摘要", exact=False) + 1, find(RE, "評等主要由本業", exact=False))]},
    {"type": "table", "collapse": True, "summary": "展開：Robotaxi 線模型 變數對帳（讀入值、用法、不一致處）", "head": [f"@對帳!{c}2" for c in "ABCDEF"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{find(RE, '實體 AI 占比摘要', exact=False) - 2}", "cols": ["A", "B", "C", "D", "E", "F"], "fmts": ["", "", "g", "", "", ""]}}]}

RK = wb["Risk"]
MR = find(RK, "未找到／未取得清單", exact=False)
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價與市場資料的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!I3"],
     "rows": [[il("px"), iv("px", "n2"), f"@In!G{inr('px')}|tag", nourl("In", f"I{inr('px')}")],
              [il("px_hk"), iv("px_hk", "n2"), f"@In!G{inr('px_hk')}|tag", nourl("In", f"I{inr('px_hk')}")],
              [il("fx"), iv("fx", "n3"), f"@In!G{inr('fx')}|tag", nourl("In", f"I{inr('fx')}")],
              [il("rf"), iv("rf", "p2"), f"@In!G{inr('rf')}|tag", nourl("In", f"I{inr('rf')}")],
              [il("cons_tp"), iv("cons_tp", "n2"), f"@In!G{inr('cons_tp')}|tag", nourl("In", f"I{inr('cons_tp')}")]]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, MR - 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未找到」與「未取得」清單"},
    {"type": "table", "collapse": True, "summary": "展開：未找到與未取得的資料、替代做法", "head": [f"@Risk!{c}{MR + 1}" for c in "ABCD"],
     "rows": [[f"@Risk!{c}{r}" for c in "ABCD"] for r in range(MR + 2, RK.max_row + 1)]}]}

cfg = {"company": "百度 Baidu", "ticker": "BIDU", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "現價接近每 ADS 淨現金，市場幾乎沒有給本業價值；本業（線上行銷下滑、AI 雲成長）值多少倍，以及 Apollo Go 在Robotaxi 線模型 的每英里經濟下能否成為價值來源",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：廣告止穩、AI 雲高成長、本業倍數高）"}, {"key": "B", "name": "情境 B（基準：最近實績延續、Apollo Go 照線模型中國基準）"},
                     {"key": "C", "name": "情境 C（保守：廣告續跌、晶片受限、本業倍數低）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
