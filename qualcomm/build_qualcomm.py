# Qualcomm（QCOM）個股模型建置：把 model_qualcomm.py 的推導量寫成活頁簿（每個計算格都是公式，引用 In 頁具名輸入），
# 再由 LibreOffice 重算存檔（make_v01.sh）。同時寫出 expected.json（程式值），check_qualcomm.py 比對「成品值＝程式值」。
# 用法：python3 qualcomm/build_qualcomm.py raw.xlsx expected.json rowmap.json --sens qualcomm/data/sens_v01.json
import json, os, re, sys, argparse
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.defined_name import DefinedName
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from model_qualcomm import Model, X, w, YF, YA, SC, rating, snapshot, SUM

ap = argparse.ArgumentParser(); ap.add_argument("out"); ap.add_argument("expected", nargs="?"); ap.add_argument("rowmap", nargs="?"); ap.add_argument("--sens", required=True)   # expected、rowmap 省略時不寫（ai-semis-build 只需活頁簿）
A = ap.parse_args()
VER, VDATE = "v0.2", "2026-12-25"
HERE = os.path.dirname(os.path.abspath(__file__))
m = Model(); O = m.run(); I, H, S, V = O["I"], O["H"], O["S"], O["V"]
PXD = next(r["date"] for r in m.rows if r["name"] == "px")   # 現價日（每週換價時為最新收盤日）
SJ = json.load(open(A.sens, encoding="utf-8"))
REV = m.reverse()
assert abs(SJ["base"]["tp"] - V["tp"].v) < 1e-9, "敏感度快照與現行模型不一致：請 SENS=1 重跑"
# Siliconomics 快照核對（只讀）
SNV, SNAP = snapshot()   # 現行快照（CURRENT_SNAPSHOT），不寫死版本
for i, y in enumerate(range(2026, 2030)):
    assert abs(m.base[f"gw_{y}"] - SNAP["SIF_DeployGW_Base"][i]) < 1e-9 and abs(m.base[f"cgw_{y}"] - SNAP["SIF_ITCapexPerGW"][i]) < 1e-9, y

BOLD = Font(bold=True); BLUE = Font(color="0000FF"); HDR = PatternFill("solid", fgColor="DDEBF7"); KEY = PatternFill("solid", fgColor="FFF2CC")
wb = openpyxl.Workbook(); wb.remove(wb.active)
SH = {}
def sheet(n):
    SH[n] = wb.create_sheet(n); return SH[n]
REC = []          # (ws, addr, item, fmt, first)
def put(ws, addr, x, fmt=None):
    if isinstance(x, X):
        first = x.ref is None
        if first:
            x.ref = x.nm if x.op == "in" else f"{ws.title}!{addr}"
        REC.append((ws, addr, x, fmt, first))
    else:
        ws[addr] = x
        if fmt: ws[addr].number_format = fmt
def text(ws, r, c, v, bold=False):
    ws.cell(r, c, v)
    if bold: ws.cell(r, c).font = BOLD
COL = lambda i: openpyxl.utils.get_column_letter(i)
RM = {}           # 列號對照（gen_html_json 用）
N = "#,##0.00"; P1 = "0.0%"; P2 = "0.00%"

# ───────── README（先建頁，內容最後寫）─────────
RD = sheet("README")
# ───────── In ─────────
IN = sheet("In")
text(IN, 1, 1, "In — 輸入（基準欄 E；敏感度低 D、高 F）。金額：十億美元（US$B）；每股：美元；會計年度到 9 月底。資料來源：qualcomm/data/inputs/in.csv（一個輸入一列，本頁由程式寫出）。", True)
text(IN, 2, 1, "標記：Verified（公司申報、交易所報價）／Interested-party（公司說法、券商、資料商）／Analogy／Assumed（一律給低／高）／Derived（由其他輸入推得）。情境輸入以 _A／_B／_C 結尾（A 樂觀／B 基準／C 保守）。")
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源1", "來源2／說明", "日期"], 1):
    text(IN, 3, j, h, True); IN.cell(3, j).fill = HDR
IR = {}
for k, r in enumerate(m.rows, 4):
    nm = r["name"]; IR[nm] = k
    IN.cell(k, 1, nm); IN.cell(k, 2, r["note_zh"]); IN.cell(k, 3, r["unit"])
    for c, key in ((4, "low"), (6, "high")):
        if r[key] != "": IN.cell(k, c, float(r[key]))
    put(IN, f"E{k}", I[nm], "yyyy-mm-dd" if r["unit"] == "日期" else None); IN.cell(k, 7, r["tag"]); IN.cell(k, 8, r["source"]); IN.cell(k, 9, r["source2"]); IN.cell(k, 10, r["date"])
    wb.defined_names[nm] = DefinedName(nm, attr_text=f"In!$E${k}")
RM["IR"] = IR

# ───────── Hist（實績；data/facts_qualcomm.csv）─────────
HI = sheet("Hist")
text(HI, 1, 1, "Hist — 損益與分部實績（FY2022–FY2026；US GAAP；十億美元）。來源逐列見 G 欄（SEC 10-K、XBRL companyfacts、FY2026 第四季新聞稿）；資料檔 qualcomm/data/facts_qualcomm.csv。", True)
HY = list(range(2022, 2027))
for j, h in enumerate(["項目", "單位"] + [f"FY{y}A" for y in HY] + ["來源"], 1):
    text(HI, 3, j, h, True); HI.cell(3, j).fill = HDR
lab = {}
import csv as _csv
for r in _csv.DictReader(open(os.path.join(HERE, "data", "facts_qualcomm.csv"), encoding="utf-8")):
    lab.setdefault(r["name"], (r["label"], r["unit"], r["source"]))
HR = {}; rr = 4
for n, (lb, u, src) in lab.items():
    HR[n] = rr; text(HI, rr, 1, lb); text(HI, rr, 2, u); text(HI, rr, 8, src)
    for i, y in enumerate(HY):
        if y in H[n]: put(HI, f"{COL(3 + i)}{rr}", H[n][y], P1 if u == "%" else N)
    rr += 1
rr += 1
def hchk(label, f, ys):
    global rr
    text(HI, rr, 1, label)
    for y in ys:
        put(HI, f"{COL(3 + HY.index(y))}{rr}", f(y), "0.000")
    rr += 1
hchk("核對：手機＋車用＋IoT − QCT 營收（應為 0）", lambda y: H["hs"][y] + H["au"][y] + H["io"][y] - H["qct"][y], [2023, 2024, 2025, 2026])
hchk("核對：QCT＋QTL＋QSI＋非報導分部＋未分配 − 營收（應為 0）", lambda y: H["qct"][y] + H["qtl"][y] + H["nonrep"][y] + H["qsi_rev"][y] + H["unalloc_rev"][y] - H["rev"][y], [2024, 2025, 2026])
hchk("核對：營收 − 營業成本 − 研發 − 管銷 − 其他 − 營業利益（應為 0）", lambda y: H["rev"][y] - H["cogs"][y] - H["rd"][y] - H["sga"][y] - H["oth"][y] - H["ebit"][y], [2023, 2024, 2025, 2026])
hchk("核對：稅前利益 − 所得稅 − 淨利（應為 0）", lambda y: H["ebt"][y] - H["tax"][y] - H["ni"][y], HY)
RM["HR"] = HR

# ───────── PL ─────────
PL = sheet("PL")
text(PL, 1, 1, "PL — 三情境損益與推導（十億美元；每股：美元）。FY2025A、FY2026A 為實績（Hist 頁），FY2027E 起為預估。營收＝手機（不含 Apple）＋Apple 數據機＋車用＋IoT＋資料中心＋QTL 授權。", True)
text(PL, 2, 1, "資料中心營收＝AI IT 資本支出（Siliconomics 部署 GW × 每 GW IT 資本支出；會計年度＝前一日曆年 1/4＋當年 3/4）× 高通份額（Assumed）。non-GAAP 口徑排除股票薪酬與購併攤銷（與公司及共識 EPS 一致）；DCF 用 GAAP 營業利益（股票薪酬不加回）。")
PY = [2025, 2026] + YF
PC = {y: COL(3 + i) for i, y in enumerate(PY)}
text(PL, 4, 1, "情境／項目", True); text(PL, 4, 2, "單位", True)
for y in PY:
    text(PL, 4, 3 + PY.index(y), f"FY{y}{'A' if y <= 2026 else 'E'}", True)
SUMM = [("營收", "rev", N), ("手機（不含 Apple）", "hsx", N), ("Apple 數據機（晶片）", "ap", N), ("車用", "au", N), ("IoT（含 PC、工業、網通與機器人）", "io", N), ("資料中心", "dc", N),
        ("QTL 授權", "qtl", N), ("毛利率（non-GAAP）", "gm", P1), ("營業利益率（GAAP）", "opm", P1), ("EPS（GAAP 稀釋）", "eps", N), ("non-GAAP EPS", "eps_ng", N)]
SUM0 = 5; SUMH = len(SUMM) + 2
DER0 = SUM0 + 3 * SUMH + 2
DER = [("AI IT 資本支出（日曆年；Siliconomics）", "cyv", N), ("AI IT 資本支出（會計年度）", "mk", N), ("資料中心份額（占 AI IT 資本支出）", "dc_s", "0.000%"), ("資料中心營收", "dc", N),
       ("Apple 數據機（晶片）營收", "ap", N), ("手機（不含 Apple）", "hsx", N), ("手機合計", "hs", N), ("車用", "au", N), ("IoT", "io", N), ("QTL 授權", "qtl", N),
       ("QCT（不含資料中心）", "qctx", N), ("營收", "rev", N), ("營收年增", "rev_g", P1), ("QCT（不含資料中心）毛利率", "gq", P1), ("資料中心毛利率", "gdc", P1),
       ("毛利（non-GAAP）", "gp", N), ("營業費用（non-GAAP 研發＋管銷）", "opx", N), ("non-GAAP 營業利益", "ebit_ng", N), ("股票薪酬", "sbc", N), ("購併無形資產攤銷", "amort", N),
       ("營業利益（GAAP）", "ebit", N), ("營業利益率（GAAP）", "opm", P1), ("利息收入", "iinc", N), ("利息費用", "iexp", N), ("稅前利益", "ebt", N), ("所得稅", "tax", N), ("淨利", "ni", N),
       ("non-GAAP 淨利", "ni_ng", N), ("稀釋股數", "sh", "0.0000"), ("EPS（GAAP 稀釋）", "eps", N), ("non-GAAP EPS", "eps_ng", N), ("買回可用現金（FCFF＋股票薪酬 − 稅後淨利息 − 股利）", "bbcash", N), ("買回金額", "bbk", N), ("股票薪酬發行股數（十億股）", "iss", "0.0000"), ("每股股利", "dps", N), ("股利總額", "div", N),
       ("折舊攤銷", "da", N), ("資本支出", "cx", N), ("營運資金增加", "dnwc", N), ("NOPAT", "nopat", N), ("無槓桿自由現金流 FCFF", "fcff", N),
       ("收支（FCFF − 稅後淨利息 − 股利）", "gate", N)]
PR = {}
r = DER0
for s in SC:
    PR[s] = {}
    text(PL, r, 1, f"情境 {s}：推導（{'樂觀' if s == 'A' else '基準' if s == 'B' else '保守'}）", True); PL.cell(r, 1).fill = HDR; r += 1
    R = S[s]
    for lb, k, f in DER:
        PR[s][k] = r; text(PL, r, 1, lb)
        for y in YF:
            if k == "cyv":
                put(PL, f"{PC[y]}{r}", O["cy"][y], f)
            elif k == "mk":
                put(PL, f"{PC[y]}{r}", O["mk"][y], f)
            else:
                put(PL, f"{PC[y]}{r}", R[k][y], f)
        if k == "cyv":
            put(PL, f"{PC[2026]}{r}", O["cy"][2026], f)
        r += 1
    r += 1
# 實績欄（FY2025A、FY2026A）：引用 Hist
for s in SC:
    j = PR[s]
    for y in (2025, 2026):
        c = PC[y]
        put(PL, f"{c}{j['rev']}", H["rev"][y], N); put(PL, f"{c}{j['au']}", H["au"][y], N); put(PL, f"{c}{j['io']}", H["io"][y], N); put(PL, f"{c}{j['qtl']}", H["qtl"][y], N)
        put(PL, f"{c}{j['hs']}", H["hs"][y], N); put(PL, f"{c}{j['ebit']}", H["ebit"][y], N); put(PL, f"{c}{j['ni']}", H["ni"][y], N); put(PL, f"{c}{j['eps']}", H["eps"][y], N)
        put(PL, f"{c}{j['eps_ng']}", H["eps_ng"][y], N); put(PL, f"{c}{j['sh']}", H["sh"][y], "0.0000"); put(PL, f"{c}{j['sbc']}", H["sbc"][y], N); put(PL, f"{c}{j['da']}", H["da"][y], N)
        put(PL, f"{c}{j['opm']}", H["ebit"][y] / H["rev"][y], P1)
        put(PL, f"{c}{j['dps']}", H["dps"][y], N)
    c = PC[2026]
    put(PL, f"{c}{j['ap']}", I["ap_fy26"], N); put(PL, f"{c}{j['hsx']}", S[s]["hsx"][2026], N); put(PL, f"{c}{j['dc']}", H["nonrep"][2026], N); put(PL, f"{c}{j['opx']}", H["opex_ng"][2026], N)
    put(PL, f"{c}{j['ebit_ng']}", H["ebit_ng"][2026], N); put(PL, f"{c}{j['ni_ng']}", H["ni_ng"][2026], N)
    put(PL, f"{c}{j['gp']}", H["rev"][2026] - H["unalloc_rev"][2026] - H["cogs_ng"][2026], N)
    put(PL, f"{c}{j['gate']}", O["gate26"], N)
    put(PL, f"{c}{j['qctx']}", H["qct"][2026], N)
    put(PL, f"{c}{j['gq']}", 1 - H["qct_cogs"][2026] / H["qct"][2026], P1)
    put(PL, f"{PC[2025]}{j['gq']}", 1 - H["qct_cogs"][2025] / H["qct"][2025], P1)
    put(PL, f"{c}{j['cx']}", H["capex"][2026], N); put(PL, f"{PC[2025]}{j['cx']}", H["capex"][2025], N)
# 摘要（引用推導區塊）
r = SUM0
SR = {}
for s in SC:
    SR[s] = {}
    text(PL, r, 1, f"情境 {s}", True); PL.cell(r, 1).fill = KEY
    text(PL, r, 2, "樂觀" if s == "A" else "基準" if s == "B" else "保守"); r += 1
    for lb, k, f in SUMM:
        SR[s][k] = r; text(PL, r, 1, lb); text(PL, r, 2, "%" if f == P1 else "美元" if "EPS" in lb else "十億美元")
        for y in PY:
            if k == "gm":
                if y >= 2027: put(PL, f"{PC[y]}{r}", S[s]["gm"][y], f)
                else: put(PL, f"{PC[y]}{r}", (H["rev"][y] - H["cogs"][y]) / H["rev"][y], f) if y == 2025 else put(PL, f"{PC[y]}{r}", (H["rev"][y] - H["unalloc_rev"][y] - H["cogs_ng"][y]) / (H["rev"][y] - H["unalloc_rev"][y]), f)
            elif k in ("hsx", "ap") and y == 2025:
                continue
            elif k == "dc" and y == 2025:
                put(PL, f"{PC[y]}{r}", H["nonrep"][y], f)
            elif y <= 2026:
                src = {"rev": H["rev"], "au": H["au"], "io": H["io"], "qtl": H["qtl"], "eps": H["eps"], "eps_ng": H["eps_ng"]}
                if k in src: put(PL, f"{PC[y]}{r}", src[k][y], f)
                elif k == "opm": put(PL, f"{PC[y]}{r}", H["ebit"][y] / H["rev"][y], f)
                elif k == "hsx": put(PL, f"{PC[y]}{r}", S[s]["hsx"][2026], f)
                elif k == "ap": put(PL, f"{PC[y]}{r}", I["ap_fy26"], f)
                elif k == "dc": put(PL, f"{PC[y]}{r}", H["nonrep"][y], f)
            else:
                put(PL, f"{PC[y]}{r}", S[s][k][y], f)
        r += 1
    r += 1
text(PL, SUM0 + 3 * SUMH, 1, "註：FY2025A、FY2026A 的資料中心欄＝非報導分部（資料中心、QGOV、Modular）營收；FY2026A 的 Apple 拆分是假設（ap_fy26），手機合計為實績。FY2025A 的 Apple 未拆分。FY2026A 毛利率為 non-GAAP（扣除法律和解營收減項 1.20 億美元）。")
# 分部核對
r = DER0 + 3 * (len(DER) + 2)
text(PL, r, 1, "核對（應為 0）", True); r += 1
CK = r
for s in SC:
    text(PL, r, 1, f"核對：情境 {s} 分部合計 − 營收（應為 0）")
    for y in YF:
        R = S[s]; put(PL, f"{PC[y]}{r}", R["hsx"][y] + R["ap"][y] + R["au"][y] + R["io"][y] + R["dc"][y] + R["qtl"][y] - R["rev"][y], "0.000")
    r += 1
for s in SC:
    text(PL, r, 1, f"核對：情境 {s} FCFF −（NOPAT＋折舊 − 資本支出 − 營運資金增加）（應為 0）")
    for y in YF:
        R = S[s]; put(PL, f"{PC[y]}{r}", R["fcff"][y] - (R["nopat"][y] + R["da"][y] - R["cx"][y] - R["dnwc"][y]), "0.000")
    r += 1
# 標準損益表（情境 B；FY2023A–FY2030E）
r += 1
IS0 = r
text(PL, r, 1, "標準損益表（US GAAP；FY2023A–FY2026A 實績，FY2027E–FY2030E 情境 B；十億美元）", True); r += 1
ISY = [2023, 2024, 2025, 2026, 2027, 2028, 2029, 2030]
text(PL, r, 1, "項目", True); text(PL, r, 2, "單位", True)
for i, y in enumerate(ISY):
    text(PL, r, 3 + i, f"FY{y}{'A' if y <= 2026 else 'E'}", True)
ISH = r; r += 1
B_ = S["B"]
def isrow(lb, unit, fa, fe, fmt=N):
    global r
    text(PL, r, 1, lb); text(PL, r, 2, unit)
    for i, y in enumerate(ISY):
        put(PL, f"{COL(3 + i)}{r}", fa(y) if y <= 2026 else fe(y), fmt)
    r += 1
ISR = {}
for lb, unit, fa, fe, fmt in [
    ("營收", "十億美元", lambda y: H["rev"][y], lambda y: B_["rev"][y], N),
    ("營業成本", "十億美元", lambda y: H["cogs"][y], lambda y: B_["rev"][y] - B_["gp"][y] + B_["amort"][y], N),
    ("毛利", "十億美元", lambda y: H["rev"][y] - H["cogs"][y], lambda y: B_["gp"][y] - B_["amort"][y], N),
    ("毛利率", "%", lambda y: (H["rev"][y] - H["cogs"][y]) / H["rev"][y], lambda y: (B_["gp"][y] - B_["amort"][y]) / B_["rev"][y], P1),
    ("營業費用", "十億美元", lambda y: H["rd"][y] + H["sga"][y] + H["oth"][y], lambda y: B_["opx"][y] + B_["sbc"][y], N),
    ("營業利益", "十億美元", lambda y: H["ebit"][y], lambda y: B_["ebit"][y], N),
    ("營業利益率", "%", lambda y: H["ebit"][y] / H["rev"][y], lambda y: B_["opm"][y], P1),
    ("其他收入（利息與投資淨額）", "十億美元", lambda y: H["ebt"][y] - H["ebit"][y], lambda y: B_["iinc"][y] - B_["iexp"][y], N),
    ("稅前利益", "十億美元", lambda y: H["ebt"][y], lambda y: B_["ebt"][y], N),
    ("所得稅", "十億美元", lambda y: H["tax"][y], lambda y: B_["tax"][y], N),
    ("稅後淨利", "十億美元", lambda y: H["ni"][y], lambda y: B_["ni"][y], N),
    ("稀釋股數", "十億股", lambda y: H["sh"][y], lambda y: B_["sh"][y], "0.000"),
    ("EPS（稀釋）", "美元", lambda y: H["eps"][y], lambda y: B_["eps"][y], N)]:
    ISR[lb] = r; isrow(lb, unit, fa, fe, fmt)
text(PL, r, 1, "註：FY2026A 所得稅為負：遞延稅資產備抵迴轉 57 億美元（一次性；10-K）。FY2027E 起營業成本含購併攤銷、營業費用含股票薪酬（實績年度兩者分散在成本與費用中）。"); r += 1
text(PL, r, 1, "核對：標準損益表 營收 − 營業成本 − 營業費用 − 營業利益（應為 0）")
for i, y in enumerate(ISY):
    if y >= 2027:
        put(PL, f"{COL(3 + i)}{r}", B_["rev"][y] - (B_["rev"][y] - B_["gp"][y] + B_["amort"][y]) - (B_["opx"][y] + B_["sbc"][y]) - B_["ebit"][y], "0.000")
r += 1
RM.update(PR=PR, SR=SR, ISR=ISR, ISH=ISH, CK=CK, PC=PC)

# ───────── DCF ─────────
DC = sheet("DCF")
text(DC, 1, 1, "DCF — 無槓桿自由現金流（FCFF）折現明細（三情境；十億美元）。評價日 2026-12-31；資產負債表日 2026-09-27；FY2027 只計 stub 期以後的部分（1 − stub_frac），各年期中折現。", True)
text(DC, 3, 1, "項目", True)
for i, y in enumerate(YF):
    text(DC, 3, 3 + i, f"FY{y}E", True)
DR = {}; r = 4
for s in SC:
    R = S[s]; d = V["S"][s]; DR[s] = {}
    text(DC, r, 1, f"情境 {s}：DCF 明細", True); DC.cell(r, 1).fill = HDR; r += 1
    for lb, get, f in [("營業利益 EBIT（GAAP）", lambda y: R["ebit"][y], N), ("NOPAT", lambda y: R["nopat"][y], N), ("折舊攤銷", lambda y: R["da"][y], N), ("資本支出", lambda y: R["cx"][y], N),
                       ("營運資金增加", lambda y: R["dnwc"][y], N), ("無槓桿自由現金流 FCFF", lambda y: R["fcff"][y], N), ("計入比例（FY2027 扣除 stub 期）", lambda y: O["wt"][y], "0.0000"),
                       ("折現期間（年，期中）", lambda y: O["tau"][y], "0.0000"), ("折現因子", lambda y: d["df"][y], "0.0000"), ("FCFF 現值", lambda y: d["pv"][y], N)]:
        DR[s][lb] = r; text(DC, r, 1, lb)
        for i, y in enumerate(YF):
            put(DC, f"{COL(3 + i)}{r}", get(y), f)
        r += 1
    text(DC, r, 1, "終值（FY2032 後；NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g））"); put(DC, f"H{r}", d["tv"], N); DR[s]["tv"] = r; r += 1
    text(DC, r, 1, "終值現值"); put(DC, f"H{r}", d["pv_tv"], N); r += 1
    text(DC, r, 1, f"核對：情境 {s} 明確期現值合計 − Val 明確期 FCFF 現值（應為 0）"); put(DC, f"C{r}", SUM(*d["pv"].values()) - d["pv_sum"], "0.000"); r += 2
RM["DR"] = DR

# ───────── Val ─────────
VA = sheet("Val")
text(VA, 1, 1, "Val — 估值（美元）。目標價＝DCF（情境加權）× tp_w_dcf ＋ Comparable（相對倍數調整後）×（1 − tp_w_dcf）。評等依常設規則；收支關卡未過且評等為買進以上時改為「收支不足」。", True)
text(VA, 2, 1, "Comparable 用 non-GAAP EPS（與同業共識前瞻 P/E 同口徑）；DCF 用 GAAP 營業利益（股票薪酬視為費用，不加回）。")
VR = {}
def vrow(r, key, label, vals, fmt=N, note=""):
    VR[key] = r; text(VA, r, 1, label)
    for c, v in zip("BCD", vals):
        if v is not None: put(VA, f"{c}{r}", v, fmt)
    if note: text(VA, r, 5, note)
text(VA, 4, 1, "0. 目標價", True)
text(VA, 5, 1, "0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；明細見 DCF 頁）", True)
for j, h in enumerate(["項目", "A（樂觀）", "B（基準）", "C（保守）", "說明"], 1):
    text(VA, 6, j, h, True); VA.cell(6, j).fill = HDR
D3 = lambda k: [V["S"][s][k] for s in SC]
vrow(7, "beta", "β＝(β_u＋beta_adj) ×（1＋（1 − tax_w）× D/E）", [V["beta"]], "0.000", f"自算產業 β：US 半導體無槓桿 β_u（Blume 調整後）依本公司市值 D/E {V['beta_de'].v:.4f}（＝(債務＋租賃) ÷ 市值）重新加槓桿（Hamada；docs/plan/自算產業β_20261105.md，同 arm/）")
vrow(8, "ke", "股權成本 ke＝rf ＋ β × ERP", [V["ke"]], P2, "rf 為美國 10 年期公債殖利率；美國不加國家風險溢酬")
vrow(9, "kdat", "稅後債務成本 kd ×（1 − t）", [V["kdat"]], P2)
vrow(10, "wE", "權益占資本 E ÷（E＋D）（市值；D＝債務＋租賃）", [V["wE"]], P2)
vrow(11, "wacc", "WACC", [V["wacc"]], P2, "(E × ke ＋ D × kd ×（1 − t）) ÷ (E ＋ D)＋wacc_adj")
vrow(12, "g", "永續成長率 g＝MIN(g_cap, rf)＋g_adj", [V["g"]], P2)
vrow(13, "ronic", "永續期 RONIC＝WACC＋ronic_sp", [V["ronic"]], P2, "終值再投資率＝g ÷ RONIC")
vrow(14, "pv", "明確期 FCFF 現值", D3("pv_sum"), N, "FY2027（stub 後）–FY2032；明細見 DCF 頁")
vrow(15, "pvtv", "終值現值", D3("pv_tv"), N)
vrow(16, "ev", "企業價值 EV", D3("ev"), N)
vrow(17, "nc", "＋淨現金與投資（現金＋有價證券＋非上市權益投資 − 債務 − 租賃）", [V["nc"], V["nc"], V["nc"]], N, "資產負債表日 2026-09-27")
vrow(18, "stub", "＋Stub 期 FCFF（資產負債表日 → 評價日）", D3("stub"), N, "＝FY2027 FCFF × stub_frac")
vrow(19, "ncvd", "淨現金滾到評價日（＝淨現金與投資＋stub FCFF − stub 期股利）", D3("nc_vd"), N)
vrow(20, "sh", "評價用稀釋股數（含 Amazon 認股權證，庫藏股法）", [O["sh_val"]] * 3, "0.0000", "十億股；＝sh_v＋amzn_w × MAX(0, 1 − 履約價 ÷ 股價)")
vrow(21, "psvd", "DCF 情境每股價值（評價日）", D3("ps_vd"), N)
vrow(22, "ps12", "DCF 情境價值推到 12 個月後（×（1＋ke）^t_tgt − 期間股利）", D3("ps12"), N)
vrow(23, "tvsh", "  其中：終值現值占 EV", D3("tvsh"), P1)
vrow(24, "evebitda", "  隱含終值 EV／EBITDA", [V["S"][s]["tv"] / V["S"][s]["ebitda33"] for s in SC], "0.00", "終值 ÷ FY2033 EBITDA（GAAP 營業利益＋折舊攤銷，各 ×（1＋g））")
vrow(25, "dcf_tp", "DCF 目標價（情境加權）", [V["dcf_tp"]], N, "Σ 情境權重 × 情境價值（已推到 12 個月後）")
text(VA, 27, 1, "0.2 Comparable（市場主流同業前瞻 P/E；基準同業＝聯發科、NXP、Broadcom；Arm、AMD 只列對照，理由見最右欄與 README）", True)
for j, h in enumerate(["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "進基準中位數", "理由", "只列對照的前瞻 P/E"], 1):
    text(VA, 28, j, h, True); VA.cell(28, j).fill = HDR
PEERS = [("pe_mtk", "聯發科（手機 SoC、ASIC）", "2454.TW", "是", "手機晶片直接對手；2027 年手機與智慧邊緣仍約占營收一半，但客製晶片占比升高，倍數已含一部分 AI 期待"),
         ("pe_nxpi", "NXP（車用、IoT）", "NXPI", "是", "車用、工業與行動占營收約九成，對應高通的成長線"),
         ("pe_avgo", "Broadcom（客製晶片、連網、射頻）", "AVGO", "是", "無線連網、射頻、客製晶片都和高通直接競爭；但 AI 已占營收大半、成長快很多，是三家裡最勉強的一家"),
         ("pe_arm", "Arm（授權、CPU；只列對照）", "ARM", "否", "收授權費與權利金、不賣晶片，只對應高通約占營收 13% 的授權業務；倍數約 65 倍"),
         ("pe_amd", "AMD（資料中心推論、PC；只列對照）", "AMD", "否", "重疊只有 PC 與剛起步的資料中心推論；2027 年營收預期增加六到八成；AMD 模型又把高通列為同業，互相引用")]
for i, (k, nm, tk, inc, why) in enumerate(PEERS):
    rr_ = 29 + i; text(VA, rr_, 1, nm); text(VA, rr_, 2, tk); put(VA, f"{'C' if inc == '是' else 'H'}{rr_}", I[k], "0.00"); text(VA, rr_, 4, m.rows[IR[k] - 4]["date"]); text(VA, rr_, 5, m.rows[IR[k] - 4]["source"]); text(VA, rr_, 6, inc); text(VA, rr_, 7, why)
vrow(34, "peer_med", "同業前瞻 P/E 中位數", [V["peer_med"]], "0.00", "聯發科、NXP、Broadcom 三家中位數（v0.2；前版五家）；缺：Samsung System LSI、Apple 自研晶片部門（非獨立掛牌）、MediaTek 以外的手機 SoC（收盤檔無）")
vrow(35, "feps", "12 個月後的前瞻 EPS（情境加權；non-GAAP；＝w28 × FY2028＋（1 − w28）× FY2029）", [V["feps"]], N, f"目標時點＝股價日＋12 個月，再往後 12 個月；w28＝FY2028 剩餘天數 ÷ 365＝{O['w28'].v:.3f}（由股價日自動算）")
vrow(36, "comp", "Comparable 目標價（市場主流同業法）", [V["comp"]], N, "同業中位數 × 前瞻 EPS（未調整，不進加權）")
text(VA, 37, 1, "  各情境前瞻 EPS（A／B／C）"); [put(VA, f"{c}37", V["S"][s]["feps"], N) for c, s in zip("BCD", SC)]
text(VA, 39, 1, "0.5 相對倍數調整（Comparable 目標倍數＝同業中位數 × 本公司 10 年相對同業的前瞻 P/E 比；tools/relative_multiple.py 同法）", True)
for j, h in enumerate(["公司", "代號", "10 年中位數（2017–2026 年度窗口）", "納入"], 1):
    text(VA, 40, j, h, True); VA.cell(40, j).fill = HDR
for i, (k, nm, tk, inc) in enumerate([("h10_own", "高通（本公司）", "QCOM", "本公司"), ("h10_mtk", "聯發科", "2454.TW", "是"), ("h10_avgo", "Broadcom", "AVGO", "是"), ("h10_amd", "AMD", "AMD", "否（只列對照）")]):
    text(VA, 41 + i, 1, nm); text(VA, 41 + i, 2, tk); put(VA, f"C{41 + i}", I[k], "0.00"); text(VA, 41 + i, 4, inc)
text(VA, 45, 1, "Arm"); text(VA, 45, 2, "ARM"); text(VA, 45, 3, "無資料（2023 年上市）"); text(VA, 45, 4, "否")
text(VA, 46, 1, "NXP"); text(VA, 46, 2, "NXPI"); text(VA, 46, 3, "無資料（tools/data/fwd_mult_hist.csv 未收）"); text(VA, 46, 4, "否")
vrow(47, "own10", "本公司 10 年中位數（納入值）", [I["h10_own"]], "0.00")
put(VA, "B48", w(2.0)); text(VA, 48, 1, "納入的同業家數"); VR["npeer"] = 48
vrow(49, "h10p", "同業 10 年中位數的中位數", [V["h10_peer"]], "0.00")
vrow(50, "rmraw", "原始比值（本公司 ÷ 同業）", [V["rm_raw"]], "0.000", "＜1＝本公司長期比同業便宜（折價）")
vrow(51, "rm", "相對倍數調整係數", [V["rm"]], "0.000", "夾在 rm_lo～rm_hi")
vrow(52, "comp_adj", "Comparable 目標價（相對倍數調整後）", [V["comp_adj"]], N, "＝Comparable 目標價 × 調整係數；加權目標價使用本列")
vrow(53, "tmult", "目標倍數（同業中位數 × 係數）；對照高通現在與自己十年中位數", [V["peer_med"] * V["rm"], I["pe_own"], I["h10_own"]], "0.00", "B＝目標倍數、C＝高通現在的前瞻 P/E、D＝高通十年中位數")
text(VA, 54, 1, "0.3 結論", True)
for j, h in enumerate(["項目", "數值", "", "", "說明"], 1):
    text(VA, 55, j, h, True); VA.cell(55, j).fill = HDR
vrow(56, "tp", "目標價（DCF 與 Comparable 加權）", [V["tp"]], N, "tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable（相對倍數調整後）")
vrow(57, "cons", "市場共識目標價", [I["cons_tp"]], N, "stockanalysis：37 位分析師平均 185.25（中位數 175），頁面日期 2026-11-18")
vrow(58, "up", "上檔空間：加權目標價", [V["up"]], P1, f"現價＝In 頁 px（{PXD} 收盤）")
vrow(59, "up_comp", "上檔空間：Comparable 目標價（未調整）", [V["up_comp"]], P1, "市場主流同業法；不進加權")
vrow(60, "gate", "收支關卡（FY2026–FY2030 FCFF − 稅後淨利息 − 股利，情境 B；十億美元）", [O["gateB"]], N, "FY2026 為實績（營業現金流 − 資本支出 − 股利）；≥ 0 為通過")
vrow(61, "rate", "投資建議", [V["rate"]], None, "上檔 >50% 強力買進、>25% 買進、下檔 >25% 放空、>50% 強力放空，其餘中立；收支關卡未過且買進以上＝收支不足")
vrow(62, "px", f"現價（{PXD} 收盤）", [I["px"]], N)
vrow(63, "pe_own", "本公司前瞻 P/E（stockanalysis 共識）", [I["pe_own"]], "0.00")
vrow(64, "pe27", "現價 ÷ FY2027／FY2028 non-GAAP EPS（情境 B）", [I["px"] / S["B"]["eps_ng"][2027], I["px"] / S["B"]["eps_ng"][2028]], "0.00", "B 欄 FY2027、C 欄 FY2028")
vrow(65, "w_sum", "核對：情境權重合計 − 1（應為 0）", [I["tp_wA"] + I["tp_wB"] + I["tp_wC"] - 1], "0.000")
RM["VR"] = VR

# ───────── RevDCF ─────────
RVs = sheet("RevDCF")
text(RVs, 1, 1, "RevDCF — 反向 DCF（情境 B）：現價要成立，哪一項要變成多少（每次只改一項，程式二分法反解：評價日每股價值＝現價）。", True)
text(RVs, 2, 1, "反解值由 model_qualcomm.py 求出後寫入本頁（數值格）；核對列為代回模型重算的殘差。")
for j, h in enumerate(["項目", "數值", "說明"], 1):
    text(RVs, 4, j, h, True); RVs.cell(4, j).fill = HDR
RVR = {}
chk = m.ps_vd_B(None, wacc_fix=REV["i_wacc"]) - m.base["px"]
for i, (k, lb, v, f, note) in enumerate([
    ("px", "現價", I["px"], N, "In 頁 px"),
    ("psvd", "模型：情境 B 評價日每股價值", V["S"]["B"]["ps_vd"], N, "Val 頁"),
    ("wacc", "模型 WACC", V["wacc"], P2, "Val 頁"),
    ("iw", "現價隱含的 WACC", REV["i_wacc"], P2, "其餘不變"),
    ("iwchk", "核對：隱含 WACC 下的每股價值 − 現價（應為 0）", chk, "0.0000", "代回模型重算"),
    ("mm", "模型：基準的等效營業利益率", REV["mm"], P1, "FY2027–FY2032 GAAP 營業利益現值 ÷ 營收現值"),
    ("im", "現價隱含的營業利益率", REV["i_margin"], P1, "FY2027–FY2032 每年營業利益率同加一個百分比（終值隨 FY2032 變）"),
    ("ir", "現價隱含的營收倍數", REV["i_revk"], "0.000", "FY2027–FY2032 營收、毛利與 FY2027 營業費用同乘一個倍數（之後營業費用依原規則成長）"),
    ("iev", "EV 需放大為模型的倍數", REV["ev_k"], "0.000", "＝（現價 × 股數 − 淨現金滾到評價日）÷ 模型 EV")], 5):
    RVR[k] = i; text(RVs, i, 1, lb); put(RVs, f"B{i}", v if isinstance(v, X) else w(v), f); text(RVs, i, 3, note)
text(RVs, 15, 1, "(a) 營業利益率與營收只調整 FY2027–2032 年；之前年度與資產負債表不動。")
RM["RV"] = RVR

# ───────── Recon ─────────
RC = sheet("Recon")
text(RC, 1, 1, "Recon — 對帳：模型（情境 B）對公司目標與市場共識（都是 Interested-party，只作對照）。", True)
for j, h in enumerate(["項目", "對照值", "對照來源", "單位", "模型（情境 B）", "差距（模型 ÷ 對照 − 1）"], 1):
    text(RC, 3, j, h, True); RC.cell(3, j).fill = HDR
RCR = {}
for i, (lb, ref, src, u, mv) in enumerate([
    ("FY2027 EPS vs 共識（non-GAAP）", I["cons_eps27"], "stockanalysis 2026-11-18", "美元", S["B"]["eps_ng"][2027]),
    ("FY2029 EPS vs 公司目標（non-GAAP，下限）", I["co_eps29"], "Investor Day 2026-06-24", "美元", S["B"]["eps_ng"][2029]),
    ("FY2027 營收 vs 共識", I["cons_rev27"], "stockanalysis 2026-11-18", "十億美元", S["B"]["rev"][2027]),
    ("FY2027 資料中心 vs 公司目標", I["co_dc27"], "FY2026 Q4 新聞稿", "十億美元", S["B"]["dc"][2027]),
    ("FY2029 資料中心 vs 公司目標（下限）", I["co_dc29"], "Investor Day 2026-06-24", "十億美元", S["B"]["dc"][2029]),
    ("FY2029 車用 vs 公司目標", I["co_au29"], "Investor Day 2026-06-24", "十億美元", S["B"]["au"][2029]),
    ("FY2029 IoT vs 公司目標（下限）", I["co_io29"], "Investor Day 2026-06-24", "十億美元", S["B"]["io"][2029]),
    ("FY2027 資料中心 情境 A vs 公司目標", I["co_dc27"], "FY2026 Q4 新聞稿", "十億美元", S["A"]["dc"][2027])], 4):
    RCR[lb] = i; text(RC, i, 1, lb); put(RC, f"B{i}", ref, N); text(RC, i, 3, src); text(RC, i, 4, u); put(RC, f"E{i}", mv, N); put(RC, f"F{i}", mv / ref - 1, P1)
r = 13
text(RC, r, 1, "FY2027 Q1 指引（只作參考；模型沒有季度拆分）", True); r += 1
text(RC, r, 1, "FY2027 Q1 營收指引中點 × 4 ÷ 模型 FY2027 營收（情境 B）"); put(RC, f"B{r}", I["q1_rev"] * 4 / S["B"]["rev"][2027], "0.000"); RCR["q1"] = r; text(RC, r, 3, "資料中心營收逐季上升（公司說法），所以 ×4 會低估全年"); r += 1
text(RC, r, 1, "FY2027 Q1 non-GAAP EPS 指引中點 × 4 ÷ 模型 FY2027 non-GAAP EPS（情境 B）"); put(RC, f"B{r}", I["q1_eps"] * 4 / S["B"]["eps_ng"][2027], "0.000"); RCR["q1e"] = r; r += 2
text(RC, r, 1, "資料中心份額的量級（情境 B）", True); r += 1
for y in (2027, 2029):
    text(RC, r, 1, f"FY{y} 資料中心營收 ÷ AI IT 資本支出（會計年度）"); put(RC, f"B{r}", S["B"]["dc_s"][y], "0.000%"); put(RC, f"E{r}", O["mk"][y], N); text(RC, r, 3, "E 欄＝AI IT 資本支出（十億美元，Siliconomics）"); r += 1
text(RC, r, 1, f"公司 FY2029 資料中心目標 ÷ AI IT 資本支出（FY2029）"); put(RC, f"B{r}", I["co_dc29"] / O["mk"][2029], "0.000%"); r += 1
RM["RCR"] = RCR

# ───────── Sens ─────────
SE = sheet("Sens")
text(SE, 1, 1, f"Sens — 敏感度（整本重算 {SJ['n']} 案；每案改所列輸入後由程式從頭重算三情境、DCF、Comparable 與評等）。基準加權目標價 {V['tp'].v:,.2f} 美元；FY2028 EPS 為情境 B 的 non-GAAP EPS。快照 qualcomm/data/sens_v01.json。", True)
text(SE, 2, 1, f"改變評等的案數：{SJ['n_flip']}（見 G 欄）。幅度（×0.6、−5pt 等）是測試設定；單一輸入的低／高讀 In 頁 D、F 欄。")
for j, h in enumerate(["案例", "設定", "加權目標價", "相對基準", "FY2028 EPS（情境 B，non-GAAP）", "FY2028 EPS 相對基準", "投資建議", "類別", "DCF 目標價", "Comparable（調整後）"], 1):
    text(SE, 3, j, h, True); SE.cell(3, j).fill = HDR
text(SE, 4, 1, "基準"); put(SE, "C4", V["tp"], N); put(SE, "E4", S["B"]["eps_ng"][2028], N); put(SE, "G4", V["rate"], None)
r = 5
SE_ROWS = []
for o in SJ["cases"]:
    side = {"低": "（低）", "高": "（高）", "單": ""}[o["side"]]
    text(SE, r, 1, (re.sub(r"\s+\S*／\S*$", "", o['group']) + " " + o['setting'] if o['side'] != '單' else o['group']).strip()); text(SE, r, 2, o["group"] + side)
    for c, k, f in (("C", "tp", N), ("D", "rel", P1), ("E", "eps28", N), ("F", "eps_rel", P1), ("I", "dcf", N), ("J", "comp", N)):
        SE[f"{c}{r}"] = o[k]; SE[f"{c}{r}"].number_format = f
    text(SE, r, 7, o["rate"]); text(SE, r, 8, o["kind"]); SE_ROWS.append(r); r += 1
SE_END = r - 1
r += 1
text(SE, r, 1, "讀法：相對基準＝該案加權目標價 ÷ 基準 − 1；FY2028 EPS 相對基準＝該案情境 B FY2028 non-GAAP EPS ÷ 基準 − 1。估值類案例不影響 EPS。"); r += 2
H0 = r
text(SE, r, 1, "加權目標價相對基準（低案／高案；一次改一組，整本重算）", True); r += 1
for j, h in enumerate(["項目", "低案", "高案", "低案設定", "高案設定"], 1):
    text(SE, r, j, h, True); SE.cell(r, j).fill = HDR
r += 1
groups = {}
for o in SJ["cases"]:
    groups.setdefault(o["group"], {})[o["side"]] = o
order = sorted(groups.items(), key=lambda kv: -max(abs(x["rel"]) for x in kv[1].values()))
for g, d in order:
    text(SE, r, 1, g)
    lo = d.get("低") or d.get("單"); hi = d.get("高")
    SE[f"B{r}"] = lo["rel"]; SE[f"B{r}"].number_format = P1; text(SE, r, 4, lo["setting"])
    if hi: SE[f"C{r}"] = hi["rel"]; SE[f"C{r}"].number_format = P1; text(SE, r, 5, hi["setting"])
    r += 1
r += 1
text(SE, r, 1, "快照狀態：CURRENT（基準目標價與現行模型一致，建置時檢查）")
RM.update(SE_ROWS=SE_ROWS, SE_END=SE_END, H0=H0)

# ───────── Coord ─────────
CO = sheet("Coord")
text(CO, 1, 1, "Coord — 讀取的上游層級（AI 算力：Siliconomics " + SNV + " 快照；只讀）", True)
text(CO, 3, 1, "讀取項目：SIF_DeployGW_Base（CY2026–CY2029 部署 GW）、SIF_ITCapexPerGW（每 GW AI IT 資本支出）→ In 頁 gw_*、cgw_*；建置時逐值核對快照。")
text(CO, 4, 1, "用途：資料中心營收＝AI IT 資本支出 × 高通份額。份額是本模型假設（Assumed），不是 Siliconomics 的值；高通不在 Siliconomics 的加速器顆數清單內。")
text(CO, 5, 1, "另一側讀數（Wattonomics 換算，SIF_DeployGW_AltRatio）：本版不做兩讀數目標價，只列為 Sens 一案（資料中心營收 FY2027–FY2029 乘讀數比）。")
text(CO, 6, 1, "車用與機器人（實體 AI）：本版用公司揭露與成長假設，未讀實體 AI 地圖的每車運算單價（該地圖註明晶片數字權威在本專案）。")

# ───────── Sources ─────────
SO = sheet("Sources")
text(SO, 1, 1, "來源（公司申報＝Verified；公司說法、券商、資料商、媒體＝Interested-party）", True)
for i, (a_, b_) in enumerate([
    ("Qualcomm FY2026 10-K（2026-11-04）", "https://www.sec.gov/Archives/edgar/data/804328/000080432826000128/qcom-20260927.htm"),
    ("Qualcomm FY2026 第四季財報新聞稿（8-K Ex-99.1）", "https://www.sec.gov/Archives/edgar/data/804328/000080432826000127/qcom092726erex991.htm"),
    ("Qualcomm FY2024 10-K", "https://www.sec.gov/Archives/edgar/data/804328/000080432824000075/qcom-20240929.htm"),
    ("SEC XBRL companyfacts（CIK 804328）", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000804328.json"),
    ("Qualcomm 優先債發行 8-K（2026-11-13）", "https://www.sec.gov/Archives/edgar/data/804328/000110465926127163/tm2629667d1_8k.htm"),
    ("Qualcomm Investor Day 新聞稿（2026-06-24）", "https://www.qualcomm.com/news/releases/2026/06/qualcomm-accelerates-diversification-with-comprehensive-strategy"),
    ("MacRumors：Apple 數據機營收下滑快於預期（2026-07-29）", "https://macrumors.com/2026/07/29/qualcomm-apple-modem-revenue-dropping"),
    ("Fierce Network：Apple 專利授權續約", "https://www.fierce-network.com/wireless/qualcomm-renews-patent-license-deal-apple"),
    ("fourweekmba：FY2027 資料中心指引（轉述法說）", "https://fourweekmba.com/ai-qualcomm-guides-data-center-sales-to-7b-pace-2-7x-its-q1/"),
    ("stockanalysis：QCOM 統計與預測頁", "https://stockanalysis.com/stocks/qcom/statistics/ ；https://stockanalysis.com/stocks/qcom/forecast/"),
    ("stockanalysis：同業預測頁（2454.TW、ARM、AVGO）", "https://stockanalysis.com/stocks/<代號>/forecast/"),
    (f"Siliconomics {SNV} 快照", f"siliconomics/data/siliconomics_snapshot_{SNV}.json"),
    ("Bloomberg 前瞻 P/E 年度窗口中位數", "tools/data/fwd_mult_hist.csv"),
    ("收盤價", "markets/invest_map/data/closes_extra_20261221_b1.csv"),
    ("美國 10 年期公債殖利率", "software_ai/data/market_params_20261218.json")], 3):
    text(SO, i, 1, a_); text(SO, i, 2, b_)

# ───────── 寫入公式 ─────────
for ws, addr, x, fmt, first in REC:
    if first and x.op == "c":
        ws[addr] = x.v
    elif first and x.op == "in":
        ws[addr] = x.v
        ws[addr].font = BLUE
    elif first:
        ws[addr] = "=" + x.expr()
    else:
        ws[addr] = "=" + x.ref
    if fmt: ws[addr].number_format = fmt
EXP = {}
for ws, addr, x, fmt, first in REC:
    EXP[f"{ws.title}!{addr}"] = x.v
if A.expected: json.dump(EXP, open(A.expected, "w", encoding="utf-8"), ensure_ascii=False)
RM["VER"] = VER
if A.rowmap: json.dump(RM, open(A.rowmap, "w", encoding="utf-8"), ensure_ascii=False)

# ───────── README（文字；數字取自程式值）─────────
f2 = lambda v: f"{v:,.2f}"; pc = lambda v: f"{v * 100:+.1f}%"
SBv = S["B"]
_cs = lambda pre: [o for o in SJ['cases'] if o['group'].startswith(pre)][0]
top3 = sorted([g for g in groups.items() if all(x["kind"] != "估值" for x in g[1].values())], key=lambda kv: -max(abs(x["rel"]) for x in kv[1].values()))[:3]
README = [
    f"Qualcomm（QCOM）個股模型 {VER}（{VDATE}；現價 {PXD} 收盤）— 加權目標價 {f2(V['tp'].v)} 美元、上檔 {pc(V['up'].v)}，{V['rate'].v}。DCF {f2(V['dcf_tp'].v)}、Comparable（相對倍數調整後）{f2(V['comp_adj'].v)}。讀 Siliconomics {SNV}（部署 GW、每 GW IT 資本支出）。",
    "命題與核心問題",
    "(1) 對上投資主軸：算力硬體段多為中性偏空（靠出貨量）。高通的資料中心推論是新進者、規模小（FY2026 非報導分部營收 4.76 億美元、稅前虧損 6.07 億美元）；手機是成熟市場，Apple 改用自研數據機是確定的逆風；車用與邊緣 AI（含自駕與機器人）是成長線。核心問題：資料中心推論與車用能否抵銷手機與 Apple 的流失。",
    f"(2) 市場怎麼定價、模型認為的營運現實差在哪：現價是共識前瞻 P/E {I['pe_own'].v:.2f} 倍，同業中位數 {V['peer_med'].v:.2f} 倍，高通 10 年來一直比同業便宜（比值 {V['rm'].v:.2f}）。模型基準 FY2027 營收 {f2(SBv['rev'][2027].v)}、non-GAAP EPS {f2(SBv['eps_ng'][2027].v)}（共識 {I['cons_eps27'].v:.2f}）；FY2029 non-GAAP EPS {f2(SBv['eps_ng'][2029].v)}，低於公司目標 18 美元以上——差在資料中心份額（基準 FY2029 {f2(SBv['dc'][2029].v)} 十億美元，公司 15 以上）與 IoT（基準 {f2(SBv['io'][2029].v)}，公司 14 以上）。資料中心份額沒有實證，標 [Assumed]。",
    f"(3) 上檔空間：在門檻上。加權目標價 {f2(V['tp'].v)}（{pc(V['up'].v)}），規則上是{V['rate'].v}，但離放空界線（{f2(I['px'].v * 0.75)}）只差 {abs(V['up'].v + 0.25) * 100:.1f} 個百分點，放空與中立都站得住，不宜單獨作為方向依據。DCF（股票薪酬視為費用、WACC {V['wacc'].v * 100:.1f}%）{f2(V['dcf_tp'].v)}、同業法 {f2(V['comp_adj'].v)}，各半。目標倍數 {(V['peer_med'] * V['rm']).v:.1f} 倍，高通現在 {I['pe_own'].v:.1f} 倍、十年中位數 {I['h10_own'].v:.1f} 倍。各種讀法：" + "、".join(f"{n} {f2(_cs(k)['tp'])}（{_cs(k)['rate']}）" for n, k in (("同業加回 Arm、AMD", "同業比較法：同業加回 Arm、AMD"), ("只去掉 AMD", "同業比較法：同業加回 Arm（"), ("只去掉 Arm", "同業比較法：同業加回 AMD（"), ("再去掉 Broadcom", "同業比較法：同業再去掉 Broadcom"), ("每年股數淨減 2.5%（前版）", "買回：每年股數淨減 2.5%"), ("照公司 FY2027 資料中心與 IoT 說法", "公司說法："))) + "。",
    "重點觀察",
    f"1. 手機（含 Apple）FY2026 {f2(H['hs'][2026].v)} → 基準 FY2027 {f2(SBv['hs'][2027].v)} 十億美元：Apple 晶片營收假設由 {f2(I['ap_fy26'].v)} 降到 {f2(SBv['ap'][2027].v)}，非 Apple 手機受記憶體漲價影響年減 {abs(I['hs_g27_B'].v) * 100:.0f}%。",
    f"2. 非手機（車用＋IoT＋資料中心）FY2026 {f2((H['au'][2026] + H['io'][2026] + H['nonrep'][2026]).v)} → 基準 FY2027 {f2((SBv['au'][2027] + SBv['io'][2027] + SBv['dc'][2027]).v)}（公司說年增 60% 以上）；FY2029 {f2((SBv['au'][2029] + SBv['io'][2029] + SBv['dc'][2029]).v)}（公司目標 40 以上）。",
    f"3. 資料中心：基準份額 FY2027 {I['dc_s27_B'].v * 100:.2f}%、FY2029 {I['dc_s29_B'].v * 100:.2f}% 的 AI IT 資本支出（{f2(O['mk'][2029].v)} 十億美元）；情境 A 約等於公司目標。份額 ×0.6／×1.4，加權目標價 {pc(groups['資料中心份額（三情境、各年） ×0.6／×1.4']['低']['rel'])}／{pc(groups['資料中心份額（三情境、各年） ×0.6／×1.4']['高']['rel'])}。",
    f"4. 收支關卡（FY2026–FY2030，情境 B）：{f2(O['gateB'].v)} 十億美元，通過。FY2026 資本支出 {f2(H['capex'][2026].v)}（倍增，資料中心投入）。",
    f"5. 敏感度 {SJ['n']} 案中 {SJ['n_flip']} 案改變評等；營運面最大三項：{'、'.join(g for g, _ in top3)}。",
    "決策紀錄",
    "D1（2026-12-21；v0.2 已由 D12 取代）：同業名單依業務重疊定為 5 家（聯發科、Arm、NXP、Broadcom、AMD）；收盤檔沒有 Samsung System LSI（非獨立掛牌）。相對倍數調整只用有 10 年資料的 3 家（聯發科、Broadcom、AMD）。",
    "D2（2026-12-21）：車用 FY2027 基準年增由 25% 改為 38%：FY2026 第四季車用 19.90 億美元已年化約 80 億美元，25% 會低於現有出貨速度（論點與數據不符時改假設，不另加關卡）。",
    "D3（2026-12-21）：Comparable 用 non-GAAP EPS（同業共識前瞻 P/E 同口徑）；DCF 用 GAAP 營業利益、股票薪酬不加回（docs/plan/個股DCF標準規格.md 預設）。",
    "D4（2026-12-21）：Apple FY2026 晶片營收 65 億美元為推論（兩大客戶各占 22%、20% 扣 QTL 權利金），公司未揭露，標 [Assumed]，Sens 5.5／7.5。",
    f"D5（2026-12-21，獨立核對後修正）：β 改用自算產業 β（US 半導體 β_u 1.884，依市值 D/E 重新加槓桿＝2.025）；rf 改 2026-12-18 美國 10 年期公債 4.98%；WACC 14.25%、DCF 60.84、加權目標價 192.67（v0.1.0 當時值）。同業名單案例的相對倍數調整改用同一份名單。遞延稅資產（FY2026 備抵迴轉 57 億美元）未計入估值橋（同專案其他美股模型），計入約每股 +4–5 美元。細節見 qualcomm/README.md 決策紀錄。",
    "D12（2026-12-25，v0.2）：同業前瞻 P/E 全部換成財報後共識；基準名單由五家改三家（聯發科、NXP、Broadcom）。理由是營收組合與成長率：Arm 不賣晶片、只對應授權業務；AMD 重疊小、成長快很多，且兩個模型互列同業。前版五家在換價前的中位數恰好就是 AMD 一家。Broadcom 也有 AI 占比過高的問題，留下是因為它在連網、射頻、客製晶片與高通直接競爭，而且只剩兩家時中位數等於平均、歷史倍數調整只靠聯發科一家；去掉它評等會變放空，已並列。",
    f"D13（2026-12-25，v0.2 第二輪）：買回改由模型自己的自由現金流負擔。前版「每年股數淨減 2.5%」一年約需 88 億美元，超過可用現金；改為買回金額＝可用現金（FCFF＋股票薪酬 − 稅後淨利息 − 股利）× bb_pay，均價＝現價 × bb_px，再加回股票薪酬發行的股數。基準 FY2027–FY2029 買回 {f2(S['B']['bbk'][2027].v)}、{f2(S['B']['bbk'][2028].v)}、{f2(S['B']['bbk'][2029].v)} 十億美元，股數 {S['B']['sh'][2026].v:.3f} → {S['B']['sh'][2029].v:.3f} 十億股。",
    "D14（2026-12-25）：Amazon 認股權證（含未歸屬）以庫藏股法計入評價股數，因為模型的資料中心營收可能含 Amazon 訂單；同業法的權重改由股價日自動推算；高通與聯發科的前瞻 EPS 換成專案共用值；Broadcom 留在名單但屬最勉強的一家，拿掉的結果並列。",
    "整合待辦（由主持者整合；本版沒有改共用檔）：見 qualcomm/README.md 最後一節。",
]
for i, t in enumerate(README, 1):
    RD.cell(i, 1, t)
RD["A1"].font = BOLD
RD.column_dimensions["A"].width = 160
wb.save(A.out)
print("寫出", A.out, "公式／數值格", len(REC))
