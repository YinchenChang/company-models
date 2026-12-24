# 產生 physical_ai/xiaomi/html.json（個股 HTML 版面規格 v1.3；tools/company_html/build_company_html.py 讀取）。
# 列號一律依 xlsx 的標籤（A 欄文字或 In 頁鍵）找，不寫死；模型改版移列後重跑本檔即可。設定檔內不寫數字（全部為儲存格參照）。
# 用法：python3 physical_ai/xiaomi/gen_html_json.py [成品 xlsx]（預設 dist/ 內唯一的 xlsx）→ physical_ai/xiaomi/html.json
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

LAB = dict(ph="手機營收", iot="IoT 與生活消費產品營收", int="互聯網服務營收", oth="其他相關業務營收", aiot="手機×AIoT 營收",
           ev="智能電動汽車營收（命題模組 1）", newo="AI 與其他新業務營收", hum="人形機器人營收（命題模組 2）", evai="智能電動汽車等創新業務營收",
           rev="營收", gr="營收年增率", pash="實體 AI（汽車＋人形）占營收", mkt="中國乘用車國內零售（萬台；讀線 2）", shr="小米中國市占",
           ovr="海外交付 ÷ 國內交付", dlv="汽車交付（台）", asp="汽車平均售價（千元）", hship="全球人形出貨（台；讀線 4）", hshr="小米人形份額",
           hpx="人形每台售價（US$）", hunits="小米人形出貨（台）", gmev="創新業務毛利率（汽車與新業務）", gpev="創新業務毛利（汽車與新業務）",
           opxev="創新業務營業費用（含 AI 投入）", aiop="手機×AIoT 核心營業利益", evop="創新業務營業利益（汽車與新業務）", hop="人形營業利益（模組推算）",
           cogs="營業成本", gp="毛利", gm="毛利率", opex="營業費用合計（研發、銷售、行政）", core="核心營業利益（毛利 − 營業費用）",
           othop="其他營業項目（投資公允價值變動、其他收入、權益法）", op="營業利益（IFRS 經營利潤）", opm="營業利益率", nonop="業外收支（財務收入淨額）",
           pbt="稅前利益", tax="所得稅", nit="淨利（含少數股東）", nci="少數股東損益", ni="歸屬母公司淨利", nim="淨利率", nig="淨利年增率",
           sh="稀釋加權股數（百萬股）", eps="EPS（人民幣）", epsh="EPS（港元；現價日匯率）", nopat="NOPAT（核心營業利益為正時 ×(1 − 稅率)）",
           cx="資本支出", da="折舊攤銷", dwc="營運資金增加", fcff="FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", div="股利",
           fcfad="自由現金流扣股利（收支關卡用）", nc="期末淨現金（現金與定存 − 借款 − 類債務；未計買回）", evf="創新業務分部 FCFF", hf="人形分部 FCFF")
PR = {}
for s, nm in (("A", "情境 A（樂觀）"), ("B", "情境 B（基準）"), ("C", "情境 C（保守）")):
    h = find(P, nm)
    PR[s] = dict(hdr=h + 1, **{k: find(P, t, h) for k, t in LAB.items()})
B = PR["B"]
STD = list("CDEFGHIJ")          # PL：C＝FY2023 … J＝FY2030（標準損益表 3＋5 年）
FCS = list("FGHIJKLMNO")        # FY2026 起
def pl(k, s="B", c1="C", c2="O"): return f"@PL!{c1}{PR[s][k]}:{c2}{PR[s][k]}"

VT = dict(ai="手機×AIoT EV（EV／前瞻 NOPAT × FY2028 分部 NOPAT，RMB m）", ev="實體 AI：創新業務（汽車與 AI 等新業務）分部 DCF（目標時點，RMB m）",
          h="實體 AI：人形機器人分部 DCF（目標時點，RMB m）", inv="長期投資（FVTPL × 計入比例＋攤銷成本＋權益法帳面，RMB m）", gross="分部與投資合計（RMB m）",
          hd="− 控股折價（RMB m）", nct="＋目標時點淨現金（FY2027 年底，RMB m）", nci="− 少數股東權益（帳面值，RMB m）", eq="股權價值（RMB m）",
          shs="評價日股數（百萬股）", tps="各情境目標價（分部加總每股，港元）", apps="其中：實體 AI 分部（創新業務＋人形）每股（港元）",
          cmps="其中：其他（手機×AIoT、投資、淨現金、少數股東）每股（港元）",
          tp="加權目標價（港元／股；分部加總）", dcf="實體 AI 分部 DCF 每股（情境加權）",
          cmp="倍數與資產負債項目每股（情境加權；手機×AIoT 倍數、長期投資、淨現金、少數股東）", px="現價（In 頁 px）", up="上檔空間",
          rt="估值評等（只看上檔空間）", gate="收支關卡：FY2026–FY2030 FCFF 扣股利合計（RMB m；情境 A／B／C）", gj="入不敷出判定", rec="投資建議",
          dist="距最近級距邊界（百分點）", bnd="翻轉目標價：升一級／降一級", segh="分部表（情境 B；占總價值＝÷ 股權價值）",
          apsw="實體 AI 分部價值從情境 C 到情境 A 的每股變動（港元）", hsw="其中人形：情境 C 到情境 A 的每股變動（港元）",
          aprev="實體 AI（汽車＋人形）占營收 FY2026", aprev30="實體 AI（汽車＋人形）占營收 FY2030（情境 B）",
          apval="實體 AI 分部占股權價值（情境 B）", coreval="手機×AIoT 占股權價值（情境 B）", ncval="淨現金占股權價值（情境 B）",
          evop30="創新業務營業利益 FY2030（RMB m；情境 A／B／C）", dlv30="汽車交付 FY2030（台；情境 A／B／C）", hum30="人形營收 FY2030（RMB m；情境 A／B／C）",
          a1="上檔歸因：實體 AI 分部（創新業務＋人形）貢獻", a2="上檔歸因：手機×AIoT 與其他（未調整倍數）貢獻", a3="上檔歸因：相對倍數調整貢獻",
          cash="現價隱含：每股淨現金（2026-06-30 淨現金 ÷ 股數 ÷ 匯率，港元）", mkt="現價隱含：營運分部與投資的價值（市值 − 淨現金 ＋ 少數股東，RMB m）",
          impm="現價隱含：手機×AIoT EV／NOPAT（假設創新業務、人形、長期投資照情境 B，未扣控股折價）", pd2="期間：持有（股價日 → 目標價時點，年）",
          wk="集團 WACC／ke／創新業務折現率／人形折現率／g", pe="隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS（港元）", pe0="現行前瞻 P/E：現價 ÷ 情境 B FY2027 EPS（港元）")
VR = {k: find(V, t) for k, t in VT.items()}
SEG0 = VR["segh"] + 2; SEG1 = find(V, "分部表：股權價值合計")
def vv(k, col="B", f=""): return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")
def iv(k, f=""): return f"@In!E{inr(k)}" + (f"|{f}" if f else "")
def il(k): return f"@In!B{inr(k)}"
def nourl(sh, coord, f=""):
    v = wb[sh][coord].value
    return "（出處含網址，見 xlsx）" if isinstance(v, str) and "http" in v else f"@{sh}!{coord}" + (f"|{f}" if f else "")

DK = {k: find(D, t) for k, t in dict(ke="ke（股權成本）", e="股權市值 E（RMB m）", dd="負債 D（有息借款＋租賃）", kd="稅後 kd", wacc="集團 WACC",
                                       ra="創新業務折現率（集團 WACC＋分部溢酬）", rh="人形折現率（集團 WACC＋分部溢酬）", g="永續成長率 g＝MIN(g_cap, rf)", ronic="RONIC（創新業務）").items()}
SEGN = {"ev": "創新業務（汽車與新業務）", "h": "人形機器人"}
DBLK = {}
for seg, nm in SEGN.items():
    for s, sn in (("A", "樂觀"), ("B", "基準"), ("C", "保守")):
        DBLK[(seg, s)] = find(D, f"情境 {s}（{sn}）：{nm}")
def dsc(seg, lab, exact=True):
    return [f"@DCF!B{find(D, lab, DBLK[(seg, s)], exact=exact)}" for s in "ABC"]
DITEMS = [("明確期現值合計", "n0"), ("終值（FY2035 年底；下限 0）", "n0"), ("每股（港元；目標時點）", "n2"), ("終值自洽檢查（DCF 標準規格第 4 節：FY2035 營業利益須為正）", "")]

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
               {"type": "note", "parts": ["讀法：結果最敏感的是同業組成（是否含 Apple）、手機×AIoT 倍數與毛利率、創新業務的市占與毛利率，其次是控股折價與長期投資計入比例；人形參數對加權目標價的影響很小。"]},
               {"type": "kv", "items": [["@Sens!A6", "@Sens!D6|n2"], ["模型狀態", "@Sens!D7"], ["build_id", "@Sens!D3"]]}]
if oth:
    sens_blocks.append(dict(TOR, title="加權目標價相對基準：只看單一情境、集團 WACC 九個百分點、終值替代法", rows=",".join(map(str, oth))))
for side, rs in (("低", lo), ("高", hi)):
    shown = set(map(int, main_tor(side, rs)["rows"].split(",")))
    rest = [r for r in small(rs) if r not in shown]
    if rest:
        sens_blocks.append(dict(TOR, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, rest)), collapse=True,
                                summary=f"展開：輸入取{side}值、變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（加權目標價、實體 AI 分部每股、情境 B 收支關卡與估值評等）",
                    "head": [f"@Sens!{c}{SH}" for c in "ABDEFGH"],
                    "rowgen": {"sheet": "Sens", "rows": f"{SH + 1}-{s_end}", "cols": ["A", "B", "D", "E", "F", "G", "H"], "fmts": ["", "", "n2", "sp1", "n2", "n0", ""]}})
sens = {"id": "sens", "title": "敏感度", "blocks": sens_blocks}

hero = {"rec": vv("rec"),
        "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n2"), ["上檔空間 ", vv("up", "B", "sp1")]],
                  [f"@Val!A{VR['dcf']}", vv("dcf", "B", "n2"), ""],
                  [f"@Val!A{VR['cmp']}", vv("cmp", "B", "n2"), ""],
                  [il("px"), iv("px", "n2"), ["股價基準日 ", iv("px_date")]]],
        "note": ["估值評等", vv("rt"), "，收支關卡", vv("gj"), "。評等主要由手機×AIoT 倍數與淨現金決定，實體 AI 分部占股權價值 ", vv("apval", "B", "p1"),
                 "，不反映人形前景；距評等邊界 ", vv("dist", "B", "n1"), " 個百分點。"]}

thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "theme", "title": "營收依官方分部子列堆疊（百萬人民幣）與實體 AI 占營收：FY2026–FY2035（情境 B）", "x": f"@PL!F{B['hdr']}:O{B['hdr']}", "fmt": "n0", "fmt_r": "p1", "stack": True, "pad": 1.3,
     "total": pl("rev", "B", "F"),
     "bars": [{"name": [f"@PL!A{B[k]}"], "y": pl(k, "B", "F"), "color": c} for k, c in (("ph", "#6fa8dc"), ("iot", "#9fc5e8"), ("int", "#0b7a80"), ("oth", "#bbbbbb"),
                                                                                       ("ev", "#c29a2b"), ("newo", "#e6c87a"), ("hum", "#b4472f"))],
     "lines": [{"name": [f"@PL!A{B['pash']}"], "y": pl("pash", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝手機×AIoT 四條子列與創新業務三條子列（合計等於營收）；折線＝汽車＋人形占營收（右軸）。FY2026 為上半年公告、第三季媒體轉述加第四季假設；FY2027 起為模型。"},
    {"type": "h3", "text": "命題"},
    {"type": "list", "ordered": True, "items": [
        "@README!A3",
        ["承重變數：手機×AIoT EV／前瞻 NOPAT（情境 B ", iv("mult_B", "n1"), " 倍，同業中位數）、手機毛利率（情境 B ", iv("gmph_B", "p0"), "）、FY2030 汽車中國市占（情境 B ",
         iv("sh30_B", "p1"), "）與創新業務毛利率（", iv("evgm_B", "p0"), "）。"]]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆（依模型計算）", "parts": ["@README!A4"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [
        ["估值：加權目標價 ", vv("tp", "B", "n2"), " 港元，對現價 ", iv("px", "n2"), " 港元上檔 ", vv("up", "B", "sp1"), "；估值評等", vv("rt"), "、投資建議", vv("rec"),
         "。情境 A／B／C 目標價 ", vv("tps", "B", "n2"), "／", vv("tps", "C", "n2"), "／", vv("tps", "D", "n2"), "。"],
        ["市場定價：每股淨現金 ", vv("cash", "B", "n2"), " 港元；現價隱含手機×AIoT EV／NOPAT ", vv("impm", "B", "n1"), " 倍（創新業務照情境 B）。"],
        "@README!A6",
        ["創新業務（情境 B）：FY2030 汽車交付 ", vv("dlv30", "C", "n0"), " 台、分部營業利益 ", vv("evop30", "C", "n0"), " 百萬元；人形 FY2030 營收 ", vv("hum30", "C", "n0"), " 百萬元。"],
        "@README!A7"]},
    {"type": "h3", "text": "範圍"},
    {"type": "note", "parts": ["@README!A8"]}]}

valuation = {"id": "valuation", "title": "估值（分部加總）", "blocks": [
    {"type": "bars", "title": "目標價與現價（港元／股；豎線＝現價）", "fmt": "n2",
     "items": [{"label": ["情境 A：", f"@Val!A{VR['tps']}"], "value": vv("tps", "B"), "series": 1}, {"label": ["情境 B：", f"@Val!A{VR['tps']}"], "value": vv("tps", "C"), "series": 1},
               {"label": ["情境 C：", f"@Val!A{VR['tps']}"], "value": vv("tps", "D"), "series": 2},
               {"label": f"@Val!A{VR['tp']}", "value": vv("tp"), "series": 0}, {"label": il("cons_tp"), "value": iv("cons_tp"), "series": 1}],
     "ref": {"label": il("px"), "value": iv("px")}},
    {"type": "note", "parts": ["@Val!A1"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("tp", "n2"), ("dcf", "n2"), ("cmp", "n2"), ("px", "n2"), ("up", "sp1"), ("rt", ""), ("gj", ""), ("rec", ""), ("dist", "n1"), ("bnd", ""))]},
    {"type": "table", "caption": "分部表（情境 B）", "head": [f"@Val!{c}{VR['segh'] + 1}" for c in "ABCDEF"],
     "rowgen": {"sheet": "Val", "rows": f"{SEG0}-{SEG1}", "cols": ["A", "B", "C", "D", "E", "F"], "fmts": ["", "n0", "n2", "p1", "", ""]}},
    {"type": "table", "caption": "分部加總：三情境（百萬人民幣；每股為港元）", "head": ["@Val!A3", "@Val!B3", "@Val!C3", "@Val!D3", "@Val!E3"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['ai']}-{VR['cmps']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n0", "n0", "n0", "n0"],
                "row_fmt": {str(VR[k]): {c: "n2" for c in "BCDE"} for k in ("tps", "apps", "cmps")}}},
    {"type": "table", "caption": "實體 AI 占比與分部（情境 A／B／C）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@Val!A{VR[k]}"] + [f"@Val!{c}{VR[k]}|{f}" for c in "BCD"] for k, f in (("gate", "n0"), ("evop30", "n0"), ("dlv30", "n0"), ("hum30", "n0"))]
             + [[f"@Val!A{VR[k]}", vv(k, "B", f), "", ""] for k, f in (("aprev", "p1"), ("aprev30", "p1"), ("apval", "p1"), ("coreval", "p1"), ("ncval", "p1"), ("apsw", "n2"), ("hsw", "n2"))]},
    {"type": "h3", "text": "折現率（創新業務與人形分部 DCF 使用）"},
    {"type": "kv", "items": [[f"@DCF!A{DK['ke']}", f"@DCF!B{DK['ke']}|p2"], [f"@DCF!A{DK['kd']}", f"@DCF!B{DK['kd']}|p2"], [f"@DCF!A{DK['wacc']}", f"@DCF!B{DK['wacc']}|p2"],
                             [f"@DCF!A{DK['ra']}", f"@DCF!B{DK['ra']}|p2"], [f"@DCF!A{DK['rh']}", f"@DCF!B{DK['rh']}|p2"], [f"@DCF!A{DK['ronic']}", f"@DCF!B{DK['ronic']}|p2"], [f"@DCF!A{DK['g']}", f"@DCF!B{DK['g']}|p2"]]},
    {"type": "table", "caption": "創新業務分部 DCF 彙總（百萬人民幣；每股為港元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{find(D, lab, DBLK[('ev', 'B')])}"] + [c + ("|" + f if f else "") for c in dsc("ev", lab)] for lab, f in DITEMS]},
    {"type": "table", "caption": "人形分部 DCF 彙總（百萬人民幣；每股為港元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@DCF!A{find(D, lab, DBLK[('h', 'B')])}"] + [c + ("|" + f if f else "") for c in dsc("h", lab)] for lab, f in DITEMS]},
    {"type": "table", "collapse": True, "summary": "展開：折現率組成與資產負債輸入", "head": ["項目", "數值"],
     "rows": [[il(k), iv(k, f)] for k, f in (("rf", "p2"), ("beta", "n3"), ("erp", "p1"), ("crp", "p2"), ("ev_prem", "p1"), ("h_prem", "p1"), ("sh_v", "n0"), ("cash_v", "n0"),
                                               ("debt_v", "n0"), ("lease_v", "n0"), ("fund_v", "n0"), ("ipay_v", "n0"), ("ltfv_v", "n0"), ("ltac_v", "n0"), ("eqm_v", "n0"), ("mi_v", "n0"))]
             + [[f"@DCF!A{DK['e']}", f"@DCF!B{DK['e']}|n0"], [f"@DCF!A{DK['dd']}", f"@DCF!B{DK['dd']}|n0"]]},
    {"type": "table", "caption": "上檔歸因與隱含倍數", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("a1", "sp1"), ("a2", "sp1"), ("a3", "sp1"), ("cash", "n2"), ("mkt", "n0"), ("impm", "n2"), ("pd2", "n2"), ("pe", "n1"), ("pe0", "n1"), ("wk", ""))]},
    {"type": "table", "caption": "同業 EV／前瞻 NOPAT（股價基準日收盤；百度剔除只作對照）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, "n1"), f"@In!G{inr(k)}|tag"] for k in ("evn_sunny", "evn_midea", "evn_sony", "evn_apple", "evn_bidu", "peer_k", "mult_A", "mult_B", "mult_C")]},
    {"type": "table", "collapse": True, "summary": "展開：倍數、折價與權重輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in
              (("mult_B", "n1"), ("hd", "p0"), ("lti_k", "p0"), ("ltd_k", "n2"), ("ipay_k", "n2"), ("peer_k", "n0"), ("rel_k", "n2"), ("w_A", "p0"), ("w_B", "p0"), ("w_C", "p0"))]}]}

RVH = find(RC, "反解目標")
revdcf = {"id": "revdcf", "title": "反向檢驗：現價隱含什麼（整本重算反解）", "blocks": [
    {"type": "note", "parts": ["本模型以分部加總估值，未建集團反向 DCF 頁；以整本重算的反解代替：單獨調整一個情境 B 的承重驅動，求使加權目標價等於現價（上檔為零）及落在評等邊界所需的值，其他輸入不變。「無解」表示在搜尋區間內達不到。"]},
    {"type": "table", "caption": f"@Recon!A{find(RC, '反解（整本重算', exact=False)}", "head": [f"@Recon!{c}{RVH}" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"{RVH + 1}-{RC.max_row}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "", "n3", "n3", ""]}}]}

pl_sec = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "theme", "title": "營收（百萬人民幣）× 情境 A／B／C 與營業利益率（情境 B）：FY2026–FY2035", "x": f"@PL!F{B['hdr']}:O{B['hdr']}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.25,
     "bars": [{"name": ["情境 ", s, "：營收"], "y": pl("rev", s, "F"), "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#0b7a80"), ("C", "#d9a08f"))],
     "lines": [{"name": [f"@PL!A{B['opm']}", "（情境 B）"], "y": pl("opm", "B", "F"), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "三組長條＝三情境營收；折線＝情境 B 營業利益率（右軸）。FY2026 三情境相同，分化從 FY2027 開始。"},
    {"type": "note", "parts": ["會計口徑：IFRS（公司法定財報準則，人民幣）。本表為 IFRS 口徑（相當於 GAAP 口徑），股權報酬留在費用內，Non-GAAP（經調整淨利）未採用。小米的經營利潤含投資公允價值變動，本表另列「核心營業利益」與「其他營業項目」；估值只用核心營業利益。"]},
    {"type": "table", "caption": "標準損益表（IFRS；百萬人民幣，EPS 為每股）：FY2023–FY2025 實績、FY2026 上半年公告加第三季媒體轉述與第四季假設、FY2027 起情境 B",
     "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in STD],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|{f}" for c in STD] for k, f in
              (("aiot", "n0"), ("evai", "n0"), ("rev", "n0"), ("gr", "p1"), ("cogs", "n0"), ("gp", "n0"), ("gm", "p1"), ("opex", "n0"), ("core", "n0"), ("othop", "n0"),
               ("op", "n0"), ("opm", "p1"), ("nonop", "n0"), ("pbt", "n0"), ("tax", "n0"), ("nit", "n0"), ("nci", "n0"), ("ni", "n0"), ("nim", "p1"), ("nig", "p1"),
               ("sh", "n0"), ("eps", "n2"), ("epsh", "n2"))]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2026 起）", "years": f"@PL!F{B['hdr']}:O{B['hdr']}",
     "metrics": [{"name": "營收（百萬人民幣）", "fmt": "n0", "chart": True, "rows": {s: pl("rev", s, "F") for s in "ABC"}},
                 {"name": "營業利益（百萬人民幣）", "fmt": "n0", "chart": True, "rows": {s: pl("op", s, "F") for s in "ABC"}},
                 {"name": "營業利益率", "fmt": "p1", "rows": {s: pl("opm", s, "F") for s in "ABC"}},
                 {"name": "EPS（港元）", "fmt": "n2", "chart": True, "rows": {s: pl("epsh", s, "F") for s in "ABC"}},
                 {"name": "期末淨現金（百萬人民幣）", "fmt": "n0", "chart": True, "rows": {s: pl("nc", s, "F") for s in "ABC"}}]},
    {"type": "table", "collapse": True, "summary": "展開：情境 B 現金流與淨現金（百萬人民幣）", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in FCS],
     "rows": [[f"@PL!A{B[k]}"] + [f"@PL!{c}{B[k]}|n0" for c in FCS] for k in ("nopat", "da", "cx", "dwc", "fcff", "div", "fcfad", "nc", "evf", "hf")]}]}

def ptab(keys):
    return [[il(k), f"@In!D{inr(k)}|{f}", iv(k, f), f"@In!F{inr(k)}|{f}", f"@In!G{inr(k)}|tag"] for k, f in keys]
PH = ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"]
drivers = {"id": "drivers", "title": "驅動因子：手機×AIoT 子列、汽車與人形命題模組", "blocks": [
    {"type": "theme", "title": "汽車交付（台，情境 B）與平均售價（千元）：FY2026–FY2035", "x": f"@PL!F{B['hdr']}:O{B['hdr']}", "fmt": "n0", "fmt_r": "n1", "stack": False, "pad": 1.3,
     "bars": [{"name": [f"@PL!A{B['dlv']}"], "y": pl("dlv", "B", "F"), "color": "#0b7a80"}],
     "lines": [{"name": [f"@PL!A{B['asp']}"], "y": pl("asp", "B", "F"), "axis": "r", "color": "#b4472f", "labels": True}],
     "caption": "長條＝汽車交付（國內零售〔讀智慧車線模型〕× 市占，再加海外交付）；折線＝平均售價（右軸）。"},
    {"type": "note", "parts": [f"@PL!A{find(P, 'PL — ', exact=False)}"]},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照；進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{inr(f + '_scn')}", f"@In!D{inr(f + '_scn')}|{fm}", f"@In!E{inr(f + '_scn')}|{fm}", f"@In!F{inr(f + '_scn')}|{fm}"]
              for f, fm in (("gph", "p0"), ("gphm", "p0"), ("giot", "p0"), ("giotm", "p0"), ("gint", "p0"), ("gmph", "p1"), ("gmiot", "p1"), ("gmint", "p1"), ("aiox", "p1"),
                            ("mult", "n1"), ("sh30", "p1"), ("ovs", "p0"), ("aspg", "p0"), ("evgm", "p0"), ("opg", "p0"), ("cxev", "p0"), ("hsh", "p0"), ("hm", "p0"))]},
    {"type": "table", "caption": "分部推導（情境 B）：子列 → 兩個官方分部 → 營收；核對列應為零", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in FCS],
     "rowgen": {"sheet": "PL", "rows": f"{B['ph']}-{B['pash']}", "cols": ["A"] + FCS, "fmts": [""] + ["n0"] * len(FCS),
                "row_fmt": {str(B["gr"]): {c: "p1" for c in FCS}, str(B["pash"]): {c: "p1" for c in FCS}}}},
    {"type": "table", "caption": "命題模組推導（情境 B）：市場 → 市占 → 交付 → 售價；全球人形出貨 → 份額 → 售價", "head": [f"@PL!A{B['hdr']}"] + [f"@PL!{c}{B['hdr']}" for c in FCS],
     "rowgen": {"sheet": "PL", "rows": f"{B['mkt']}-{B['hunits']}", "cols": ["A"] + FCS, "fmts": [""] + ["n0"] * len(FCS),
                "row_fmt": {**{str(B[k]): {c: "p2" for c in FCS} for k in ("shr", "ovr", "hshr")}, str(B["asp"]): {c: "n1" for c in FCS}}}},
    {"type": "h3", "text": "一、手機×AIoT"},
    {"type": "table", "caption": "有敏感度區間的參數（基準進主模型；低／高只用於敏感度頁）", "head": PH,
     "rows": ptab((("gph_B", "p0"), ("gphm_B", "p0"), ("giot_B", "p0"), ("giotm_B", "p0"), ("gint_B", "p0"), ("gmph_B", "p1"), ("gmiot_B", "p1"), ("gmint_B", "p1"), ("aiox_B", "p1"), ("cxai", "p1")))},
    {"type": "h3", "text": "二、實體 AI：智能電動汽車等創新業務"},
    {"type": "table", "caption": "有敏感度區間的參數", "head": PH,
     "rows": ptab((("cn_g", "p1"), ("sh30_B", "p1"), ("ovs_B", "p0"), ("dlt_B", "p0"), ("aspg_B", "p0"), ("asp_lt", "p0"), ("evgm_B", "p0"), ("opg_B", "p0"), ("opg_lt", "p0"),
                   ("cxev_B", "p0"), ("cxev_lt", "p0"), ("new_r", "p0"), ("dlv_q4", "n0"), ("evop_q1", "n0"), ("evop_q4", "n0"), ("ev_prem", "p1")))},
    {"type": "h3", "text": "三、實體 AI：人形機器人"},
    {"type": "table", "caption": "有敏感度區間的參數", "head": PH,
     "rows": ptab((("hsh_B", "p0"), ("hm_B", "p0"), ("hpm", "n2"), ("hdecl", "p0"), ("hcx", "n2"), ("h_prem", "p1")))},
    {"type": "table", "collapse": True, "summary": "展開：讀自線模型的輸入（固定輸入）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag"] for k, f in [("cnsales_fy26", "n0"), ("hprice", "n0")] + [(f"ship_fy{y}", "n0") for y in range(26, 36)]]},
    {"type": "h3", "text": "四、全公司（現金流、折現、估值）"},
    {"type": "table", "caption": "有敏感度區間的參數", "head": PH,
     "rows": ptab((("g_anc", "p0"), ("oth_h2", "n0"), ("cx_h2", "n0"), ("cxev_r26", "p0"), ("daev_r", "p0"), ("fc_wc", "p0"), ("tax_w", "p0"), ("yld", "p1"), ("eqo", "n0"),
                   ("div_r", "p0"), ("dil_g", "p1"), ("sh_v", "n0"), ("ltd_k", "n2"), ("ipay_k", "n2"), ("peer_k", "n0"), ("tv_floor", "n0"), ("ev_stop", "n0"), ("mult_w28", "n0"), ("inv_rec", "p0"), ("ev_exit", "n0"), ("lti_k", "p0"), ("hd", "p0"), ("beta", "n3"), ("erp", "p1"), ("g_cap", "p1"), ("ronic_sp", "p1"), ("wacc_adj", "p1")))},
    {"type": "table", "collapse": True, "summary": "展開：FY2026 錨點（固定輸入）", "head": ["@In!B3", "@In!E3", "@In!G3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag"] for k, f in (("ph_q4", "n0"), ("iot_q4", "n0"), ("int_q4", "n0"), ("oth_q4", "n0"), ("dlv_q1", "n0"), ("dlv_q2", "n0"), ("dlv_q3", "n0"),
                                                                    ("asp_fy26", "n1"), ("gmph_fy26", "p1"), ("gmiot_fy26", "p1"), ("gmint_fy26", "p1"), ("gmev_fy26", "p1"),
                                                                    ("evop_q2", "n0"), ("evop_q3", "n0"), ("aiopx_fy26", "p1"), ("oth_h1", "n0"), ("tx_fy26", "p1"), ("shr_fy26", "p2"), ("inv_build", "n0"))]}]}

Q = wb["Q"]; RE = wb["對帳"]
recon = {"id": "recon", "title": "對帳：共識、季度分部與線模型變數", "blocks": [
    {"type": "table", "caption": "@Recon!A1", "head": [f"@Recon!{c}2" for c in "ABCDE"],
     "rowgen": {"sheet": "Recon", "rows": f"3-{find(RC, '加權目標價 vs 賣方平均目標價（HK$）')}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "n2", "n2", ""]}},
    {"type": "table", "caption": "季度分部營收（百萬人民幣）", "head": [f"@Q!{c}2" for c in "ABC"],
     "rowgen": {"sheet": "Q", "rows": "3-13", "cols": list("ABC"), "fmts": ["", "n0", "n0"], "row_fmt": {"12": {c: "n1" for c in "BC"}, "13": {c: "p1" for c in "BC"}}}},
    {"type": "table", "caption": "實體 AI 占比摘要（對帳頁）", "head": ["項目", "數值"],
     "rows": [[f"@對帳!A{r}", f"@對帳!C{r}|{'n2' if '港元' in RE.cell(r, 1).value else 'p1'}"] for r in range(find(RE, "實體 AI 占比摘要", exact=False) + 1, find(RE, "評等主要由", exact=False))]},
    {"type": "table", "collapse": True, "summary": "展開：線模型變數對帳（讀入值、用法、不一致處）", "head": [f"@對帳!{c}2" for c in "ABCDEF"],
     "rowgen": {"sheet": "對帳", "rows": f"3-{find(RE, '實體 AI 占比摘要', exact=False) - 2}", "cols": ["A", "B", "C", "D", "E", "F"], "fmts": ["", "", "g", "", "", ""]}}]}

RK = wb["Risk"]
MR = find(RK, "未找到／未取得清單", exact=False)
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["資料日期", "@README!A2"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "table", "caption": "股價與市場資料的日期", "head": ["@In!B3", "@In!E3", "@In!G3", "@In!I3"],
     "rows": [[il(k), iv(k, f), f"@In!G{inr(k)}|tag", nourl("In", f"I{inr(k)}")] for k, f in (("px", "n2"), ("fx_hkd", "n4"), ("fx_cny", "n4"), ("rf", "p2"), ("cons_tp", "n2"))]},
    {"type": "table", "caption": "@Risk!A1", "head": ["@Risk!A2", "@Risk!B2", "@Risk!C2", "@Risk!D2"], "rows": [[nourl("Risk", f"{c}{r}") for c in "ABCD"] for r in range(3, MR - 1)]},
    {"type": "note", "parts": ["來源清單（含網址）見 xlsx Sources 頁與 In 頁來源欄；本頁為自含網頁，不放外部網址。"]},
    {"type": "h3", "text": "「未找到」與「未取得」清單"},
    {"type": "table", "collapse": True, "summary": "展開：未找到與未取得的資料、替代做法", "head": [f"@Risk!{c}{MR + 1}" for c in "ABCD"],
     "rows": [[f"@Risk!{c}{r}" for c in "ABCD"] for r in range(MR + 2, RK.max_row + 1)]}]}

cfg = {"company": "小米集團 Xiaomi", "ticker": "1810.HK", "layout": "v1.3", "wide_text": True,
       "thesis": "@README!A3",
       "question": "手機×AIoT 在記憶體漲價下的獲利值多少倍，以及智能電動汽車在中國車市量縮與 AI 投入下何時能轉為價值來源；人形尚無營收，只占小區間",
       "scenarios": [{"key": "A", "name": "情境 A（樂觀：手機毛利回升、汽車市占與毛利率上升、人形小量量產）"}, {"key": "B", "name": "情境 B（基準：手機毛利溫和回升、汽車市占緩升、人形少量）"},
                     {"key": "C", "name": "情境 C（保守：手機續弱、汽車市占持平、人形不量產）"}],
       "hero": hero,
       "sections": [thesis, valuation, sens, revdcf, pl_sec, drivers, recon, status]}
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", X)
