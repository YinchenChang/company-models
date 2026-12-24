# Amphenol（APH）個股模型 v0.2 建置：把 model_amphenol.py 的推導量寫成活頁簿（每個計算格都是公式，引用 In 頁具名輸入），
# 再由 LibreOffice 重算存檔（make_v01.sh）。同時寫出 expected.json（程式值），check_amphenol.py 比對「成品值＝程式值」。
# 用法：python3 amphenol/build_amphenol.py raw.xlsx expected.json rowmap.json --sens amphenol/data/sens_v01.json
import json, os, re, sys, argparse, csv as _csv
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from model_amphenol import Model, X, w, YF, SC, MK, SUM, rating

ap = argparse.ArgumentParser(); ap.add_argument("out"); ap.add_argument("expected", nargs="?"); ap.add_argument("rowmap", nargs="?"); ap.add_argument("--sens", required=True)   # expected、rowmap 省略時不寫（ai-semis-build 只需活頁簿）
A = ap.parse_args()
VER, VDATE = "v0.2", "2026-12-25"
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(HERE)
m = Model(); O = m.run(); I, H, S, V = O["I"], O["H"], O["S"], O["V"]
PXD = next(r["date"] for r in m.rows if r["name"] == "px")   # 現價日（每週換價時為最新收盤日）
SJ = json.load(open(A.sens, encoding="utf-8"))
REV = m.reverse()
assert abs(SJ["base"]["tp"] - V["tp"].v) < 1e-9, "敏感度快照與現行模型不一致：請 SENS=1 重跑"
# 上游核對（只讀）：Siliconomics 快照、網通模型銅互連強度
SNAPF = open(os.path.join(ROOT, "siliconomics", "data", "CURRENT_SNAPSHOT"), encoding="utf-8").read().strip(); SILV = "v" + SNAPF.split("_v")[1][:-5]
SNAP = json.load(open(os.path.join(ROOT, "siliconomics", "data", SNAPF), encoding="utf-8"))["names"]
for i, y in enumerate(range(2026, 2030)):
    assert abs(m.base[f"gw_{y}"] - SNAP["SIF_DeployGW_Base"][i]) < 1e-9 and abs(m.base[f"cgw_{y}"] - SNAP["SIF_ITCapexPerGW"][i]) < 1e-9, y
_nw = openpyxl.load_workbook(os.path.join(ROOT, "markets", "network", "dist", "20261026_AI網通市場模型_v0.2.3.xlsx"), data_only=True)["Mkt"]
for j, y in enumerate(range(2026, 2030)):
    assert abs(m.base[f"cuint_{y}"] - _nw.cell(21, 3 + j).value / _nw.cell(27, 3 + j).value) < 1e-12, y

BOLD = Font(bold=True); BLUE = Font(color="0000FF"); HDR = PatternFill("solid", fgColor="DDEBF7"); KEY = PatternFill("solid", fgColor="FFF2CC")
wb = openpyxl.Workbook(); wb.remove(wb.active)
def sheet(n):
    return wb.create_sheet(n)
REC = []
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
RM = {}
N = "#,##0.00"; P1 = "0.0%"; P2 = "0.00%"
f2 = lambda v: f"{v:,.2f}"; pc = lambda v: f"{v * 100:+.1f}%"
MKN = {"nai": "非 AI IT datacom（伺服器、儲存、網通設備等）", "def": "國防", "air": "商用航太", "ind": "工業（含 CCS 建築佈線）", "auto": "汽車", "mob": "行動裝置", "comm": "通訊網路（含 CCS、Andrew）"}

RD = sheet("README")
# ───────── In ─────────
IN = sheet("In")
text(IN, 1, 1, "In — 輸入（基準欄 E；敏感度低 D、高 F）。金額：十億美元（US$B）；每股：美元（2026-09 一拆二後）；曆年制。資料來源：amphenol/data/inputs/in.csv（一個輸入一列，本頁由程式寫出）。", True)
text(IN, 2, 1, "標記：Verified（公司申報、交易所報價）／Interested-party（公司說法、券商、資料商）／Analogy／Assumed（一律給低／高）／Derived（由其他輸入推得）。情境輸入以 _A／_B／_C 結尾（A 樂觀／B 基準／C 保守）。")
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源1", "來源2／說明", "日期"], 1):
    text(IN, 3, j, h, True); IN.cell(3, j).fill = HDR
IR = {}
for k, r in enumerate(m.rows, 4):
    nm = r["name"]; IR[nm] = k
    IN.cell(k, 1, nm); IN.cell(k, 2, r["note_zh"]); IN.cell(k, 3, r["unit"])
    for c, key in ((4, "low"), (6, "high")):
        if r[key] != "": IN.cell(k, c, float(r[key]))
    put(IN, f"E{k}", I[nm]); IN.cell(k, 7, r["tag"]); IN.cell(k, 8, r["source"]); IN.cell(k, 9, r["source2"]); IN.cell(k, 10, r["date"])
    wb.defined_names[nm] = DefinedName(nm, attr_text=f"In!$E${k}")
RM["IR"] = IR

# ───────── Hist ─────────
HI = sheet("Hist")
text(HI, 1, 1, "Hist — 損益、分部與現金流實績（FY2023–FY2025；2026 欄＝前三季；US GAAP；十億美元；每股已按 2026-09 一拆二調整）。來源逐列見 G 欄；資料檔 amphenol/data/facts_amphenol.csv。", True)
HY = [2023, 2024, 2025, 2026]
for j, h in enumerate(["項目", "單位", "FY2023A", "FY2024A", "FY2025A", "2026 前三季A", "來源"], 1):
    text(HI, 3, j, h, True); HI.cell(3, j).fill = HDR
lab = {}
for r in _csv.DictReader(open(os.path.join(HERE, "data", "facts_amphenol.csv"), encoding="utf-8")):
    lab.setdefault(r["name"], (r["label"], r["unit"], r["source"]))
HR = {}; rr = 4
for n, (lb, u, src) in lab.items():
    HR[n] = rr; text(HI, rr, 1, lb); text(HI, rr, 2, u); text(HI, rr, 7, src)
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
hchk("核對：三分部營收 − 營收（應為 0）", lambda y: H["cs"][y] + H["hes"][y] + H["iss"][y] - H["rev"][y], HY)
hchk("核對：三分部營業利益＋公司層級 − 營業利益（應為 0）", lambda y: H["cs_oi"][y] + H["hes_oi"][y] + H["iss_oi"][y] + H["corp"][y] - H["ebit"][y], HY)
hchk("核對：營收 − 營業成本 − 併購費用 − 管銷 − 營業利益（應為 0）", lambda y: H["rev"][y] - H["cogs"][y] - H["acqx"][y] - H["sga"][y] - H["ebit"][y], HY)
hchk("核對：營業利益 − 利息 ＋ 其他收入 − 稅前利益（應為 0）", lambda y: H["ebit"][y] - H["intx"][y] + H["oinc"][y] - H["ebt"][y], HY)
hchk("核對：稅前利益 − 所得稅 − 非控制權益 − 淨利（應為 0）", lambda y: H["ebt"][y] - H["tax"][y] - H["nci"][y] - H["ni"][y], HY)
hchk("核對：2025 終端市場占比合計 − 1（應為 0）", lambda y: SUM(*[H[k][2025] for k in ("m_it", "m_ind", "m_auto", "m_comm", "m_def", "m_mob", "m_air")]) - 1, [2025])
text(HI, rr + 1, 1, "分部營業利益率（Derived）", True); rr += 2
for k, lb in (("cs", "Communications Solutions"), ("hes", "Harsh Environment Solutions"), ("iss", "Interconnect and Sensor Systems")):
    text(HI, rr, 1, f"{lb} 營業利益率")
    for i, y in enumerate(HY):
        put(HI, f"{COL(3 + i)}{rr}", H[k + "_oi"][y] / H[k][y], P1)
    HR[k + "_m"] = rr; rr += 1
RM["HR"] = HR

# ───────── PL ─────────
PL = sheet("PL")
text(PL, 1, 1, "PL — 三情境損益與推導（十億美元；每股：美元）。FY2025A 為實績，FY2026E＝前三季實績＋第四季指引（三情境相同），FY2027E 起為預估。營收＝AI（銅高速互連＋其他 AI 內容）＋七個非 AI 終端市場＋已簽約併購。", True)
text(PL, 2, 1, "AI 營收＝AI IT 資本支出（Siliconomics 部署 GW × 每 GW IT 資本支出）×〔銅互連強度（網通模型）× 轉光折減 × Amphenol 銅份額 ＋ 其他 AI 內容比〕；份額與內容比以 2026 年校準（AI 占 IT datacom 70%、其中銅 45%，皆 Assumed）。調整後口徑只排除併購相關費用（公司口徑；股票薪酬與無形資產攤銷都已扣），DCF 用 GAAP 營業利益。")
PY = [2025, 2026] + YF
PC = {y: COL(3 + i) for i, y in enumerate(PY)}
text(PL, 4, 1, "情境／項目", True); text(PL, 4, 2, "單位", True)
for y in PY:
    text(PL, 4, 3 + PY.index(y), f"FY{y}{'A' if y <= 2025 else 'E'}", True)
SUMM = [("營收", "rev", N), ("AI（IT datacom 中 AI 相關）", "ai", N)] + [(MKN[k], k, N) for k in MK] + [("已簽約併購（2027 年起增量）", "acq", N),
        ("AI 占營收", "ai_sh", P1), ("調整後營業利益率", "opm_adj", P1), ("營業利益率（GAAP）", "opm", P1), ("EPS（GAAP 稀釋）", "eps", N), ("non-GAAP EPS（公司調整後）", "eps_adj", N)]
SUM0 = 5; SUMH = len(SUMM) + 2
DER0 = SUM0 + 3 * SUMH + 2
DER = [("AI IT 資本支出（日曆年；Siliconomics）", "cyv", N), ("銅互連強度（網通模型；÷ AI IT 資本支出）", "cuint0", "0.000%"), ("銅轉光額外折減（相對網通模型）", "cpo", "0.000"),
       ("銅互連強度（含折減）", "cuint", "0.000%"), ("Amphenol 銅份額 ÷ 2026 年", "cush", "0.000"), ("AI 銅高速互連營收（背板、線纜匣、高速線）", "cu", N),
       ("其他 AI 內容 ÷ 2026 年（電源、光纖、連接器）", "othk", "0.000"), ("AI 其他內容營收", "oth", N), ("AI 營收合計", "ai", N)] + \
      [(MKN[k], k, N) for k in MK] + [("已簽約併購（2027 年起增量）", "acq", N), ("營收", "rev", N), ("營收年增", "rev_g", P1), ("非 AI 營收", "nonai", N), ("AI 占營收", "ai_sh", P1),
       ("調整後營業利益（上年＋增量營業利益率 × 營收變動）", "ebit_adj", N), ("調整後營業利益率", "opm_adj", P1), ("營業利益（GAAP；扣併購相關費用）", "ebit", N), ("營業利益率（GAAP）", "opm", P1),
       ("利息費用", "iexp", N), ("其他收入淨額", "oinc", N), ("稅前利益", "ebt", N), ("所得稅", "tax", N), ("非控制權益", "nci", N), ("歸屬母公司淨利", "ni", N), ("調整後淨利", "ni_adj", N),
       ("稀釋股數", "sh", "0.0000"), ("EPS（GAAP 稀釋）", "eps", N), ("non-GAAP EPS（公司調整後）", "eps_adj", N), ("每股股利", "dps", N), ("股利總額", "div", N),
       ("折舊攤銷", "da", N), ("資本支出", "cx", N), ("營運資金增加", "dnwc", N), ("NOPAT", "nopat", N), ("無槓桿自由現金流 FCFF", "fcff", N), ("收支（FCFF − 稅後淨利息 − 股利）", "gate", N)]
PR = {}
r = DER0
for s in SC:
    PR[s] = {}
    text(PL, r, 1, f"情境 {s}：推導（{'樂觀' if s == 'A' else '基準' if s == 'B' else '保守'}）", True); PL.cell(r, 1).fill = HDR; r += 1
    R = S[s]
    for lb, k, f in DER:
        PR[s][k] = r; text(PL, r, 1, lb)
        for y in YF:
            if k == "cyv": put(PL, f"{PC[y]}{r}", O["cy"][y], f)
            elif k == "cuint0": put(PL, f"{PC[y]}{r}", O["cuint"][y], f)
            else: put(PL, f"{PC[y]}{r}", R[k][y], f)
        if k == "cyv": put(PL, f"{PC[2026]}{r}", O["cy"][2026], f)
        if k == "cuint0": put(PL, f"{PC[2026]}{r}", O["cuint"][2026], f)
        r += 1
    r += 1
for s in SC:
    j = PR[s]; c = PC[2026]; R = S[s]
    for k in ("cu", "oth", "ai", "rev", "nonai", "ai_sh", "ebit_adj", "opm_adj", "sh", "eps", "eps_adj") + tuple(MK):
        put(PL, f"{c}{j[k]}", R[k][2026], P1 if k in ("ai_sh", "opm_adj") else "0.0000" if k == "sh" else N)
    put(PL, f"{c}{j['cuint']}", O["cuint"][2026], "0.000%")
    put(PL, f"{c}{j['gate']}", O["gate26"], N)
    c = PC[2025]
    put(PL, f"{c}{j['rev']}", H["rev"][2025], N); put(PL, f"{c}{j['ebit_adj']}", H["ebit_adj"][2025], N); put(PL, f"{c}{j['ebit']}", H["ebit"][2025], N)
    put(PL, f"{c}{j['eps']}", H["eps"][2025], N); put(PL, f"{c}{j['eps_adj']}", H["eps_adj"][2025], N); put(PL, f"{c}{j['sh']}", H["sh"][2025], "0.0000")
    put(PL, f"{c}{j['ni']}", H["ni"][2025], N); put(PL, f"{c}{j['da']}", H["da"][2025], N); put(PL, f"{c}{j['cx']}", H["capex"][2025], N)
    put(PL, f"{c}{j['opm_adj']}", H["ebit_adj"][2025] / H["rev"][2025], P1); put(PL, f"{c}{j['opm']}", H["ebit"][2025] / H["rev"][2025], P1)
# 摘要
r = SUM0; SR = {}
m25 = {"nai": None, "def": "m_def", "air": "m_air", "ind": "m_ind", "auto": "m_auto", "mob": "m_mob", "comm": "m_comm"}
for s in SC:
    SR[s] = {}
    text(PL, r, 1, f"情境 {s}", True); PL.cell(r, 1).fill = KEY
    text(PL, r, 2, "樂觀" if s == "A" else "基準" if s == "B" else "保守"); r += 1
    for lb, k, f in SUMM:
        SR[s][k] = r; text(PL, r, 1, lb); text(PL, r, 2, "%" if f == P1 else "美元" if "EPS" in lb else "十億美元")
        for y in PY:
            if y >= 2026:
                if k == "opm" and y == 2026: continue
                if k == "acq" and y == 2026: continue
                put(PL, f"{PC[y]}{r}", S[s][k][y], f)
            else:
                if k == "rev": put(PL, f"{PC[y]}{r}", H["rev"][y], f)
                elif k == "eps": put(PL, f"{PC[y]}{r}", H["eps"][y], f)
                elif k == "eps_adj": put(PL, f"{PC[y]}{r}", H["eps_adj"][y], f)
                elif k == "opm_adj": put(PL, f"{PC[y]}{r}", H["ebit_adj"][y] / H["rev"][y], f)
                elif k == "opm": put(PL, f"{PC[y]}{r}", H["ebit"][y] / H["rev"][y], f)
                elif k in m25 and m25[k]: put(PL, f"{PC[y]}{r}", H["rev"][2025] * H[m25[k]][2025], f)
        r += 1
    r += 1
text(PL, SUM0 + 3 * SUMH, 1, "註：FY2025A 終端市場＝營收 × 10-K 約略占比（IT datacom 36% 未拆 AI，故 AI 與非 AI 兩列空白）；FY2026E 終端市場＝2025 值 × 公司全年成長說法 × 縮放係數（使合計＝前三季實績＋第四季指引）；AI 占 IT datacom 70% 是假設。FY2026E 的 EPS＝前三季實績＋第四季調整後 EPS 指引（GAAP 第四季假設與調整後相同）。")
# 2026 錨點明細
r = DER0 + 3 * (len(DER) + 2)
A26 = r
text(PL, r, 1, "FY2026E 錨點：終端市場（十億美元）", True); PL.cell(r, 1).fill = HDR; r += 1
for j, h in enumerate(["終端市場", "2025 占比（10-K）", "2025 營收", "2026 成長倍數（公司說法）", "2026E（縮放後）"], 1):
    text(PL, r, j, h, True)
r += 1
A26R = {}
MKF = {"it": ("m_it", "IT datacom（含 AI）"), "def": ("m_def", "國防"), "air": ("m_air", "商用航太"), "ind": ("m_ind", "工業"), "auto": ("m_auto", "汽車"), "mob": ("m_mob", "行動裝置"), "comm": ("m_comm", "通訊網路")}
for k, (f_, lb) in MKF.items():
    A26R[k] = r; text(PL, r, 1, lb)
    put(PL, f"B{r}", H[f_][2025], P1); put(PL, f"C{r}", H["rev"][2025] * H[f_][2025], N); put(PL, f"D{r}", I[f"g26_{k}"], "0.00"); put(PL, f"E{r}", O["m26"][k], N); r += 1
text(PL, r, 1, "縮放係數（前三季實績＋第四季指引 ÷ 各市場成長說法合計）"); put(PL, f"E{r}", O["k26"], "0.0000"); A26R["k26"] = r; r += 1
text(PL, r, 1, "FY2026E 營收（前三季實績＋第四季指引）"); put(PL, f"E{r}", O["rev26"], N); r += 1
text(PL, r, 1, "AI 營收 2026E（IT datacom × ai_sh26）"); put(PL, f"E{r}", O["ai26"], N); A26R["ai26"] = r; r += 1
text(PL, r, 1, "  其中銅高速互連（× cu_mix26）"); put(PL, f"E{r}", O["cu26"], N); r += 1
text(PL, r, 1, "  其中其他 AI 內容"); put(PL, f"E{r}", O["oth26"], N); r += 1
text(PL, r, 1, "Amphenol 占 AI 銅互連市場（2026 校準）"); put(PL, f"E{r}", O["shcu"], P1); A26R["shcu"] = r; r += 1
text(PL, r, 1, "其他 AI 內容 ÷ AI IT 資本支出（2026 校準）"); put(PL, f"E{r}", O["othr"], "0.000%"); r += 1
text(PL, r, 1, "調整後營業利益 2026E（前三季實績＋第四季營收 × 第四季利益率）"); put(PL, f"E{r}", O["eba26"], N); r += 1
text(PL, r, 1, "CommScope CCS 2026 營收（公司預期；已含在上列終端市場）"); put(PL, f"E{r}", I["ccs_26"], N); A26R["ccs"] = r; r += 1
text(PL, r, 1, "CommScope CCS 占 2026E 營收"); put(PL, f"E{r}", I["ccs_26"] / O["rev26"], P1); r += 2
text(PL, r, 1, "核對（應為 0）", True); r += 1
CK = r
text(PL, r, 1, "核對：2026E 終端市場合計 − 2026E 營收（應為 0）"); put(PL, f"E{r}", SUM(*O["m26"].values()) - O["rev26"], "0.000"); r += 1
for s in SC:
    text(PL, r, 1, f"核對：情境 {s} AI＋非 AI 市場＋併購 − 營收（應為 0）")
    for y in YF:
        R = S[s]; put(PL, f"{PC[y]}{r}", R["ai"][y] + SUM(*[R[k][y] for k in MK]) + R["acq"][y] - R["rev"][y], "0.000")
    r += 1
for s in SC:
    text(PL, r, 1, f"核對：情境 {s} FCFF −（NOPAT＋折舊 − 資本支出 − 營運資金增加）（應為 0）")
    for y in YF:
        R = S[s]; put(PL, f"{PC[y]}{r}", R["fcff"][y] - (R["nopat"][y] + R["da"][y] - R["cx"][y] - R["dnwc"][y]), "0.000")
    r += 1
# 標準損益表
r += 1
text(PL, r, 1, "標準損益表（US GAAP；FY2023A–FY2025A 實績，FY2026E 前三季實績＋第四季估計，FY2027E–FY2030E 情境 B；十億美元）", True); r += 1
ISY = [2023, 2024, 2025, 2026, 2027, 2028, 2029, 2030]
text(PL, r, 1, "項目", True); text(PL, r, 2, "單位", True)
for i, y in enumerate(ISY):
    text(PL, r, 3 + i, f"FY{y}{'A' if y <= 2025 else 'E'}", True)
ISH = r; r += 1
B_ = S["B"]
# 2026E 標準損益：前三季實績＋第四季（營收指引、利益率假設、利息與稅率同預估年度）
q4e = I["q4_rev"] * I["q4_opm"]
q4ebt = q4e - I["int_exp"] * 0.25 + I["oinc"] * 0.25
q4tax = q4ebt * I["tax_r"]; q4nci = (q4ebt - q4tax) * I["nci_r"]
E26 = {"rev": O["rev26"], "ebit": H["ebit"][2026] + q4e, "ebt": H["ebt"][2026] + q4ebt, "tax": H["tax"][2026] + q4tax, "nci": H["nci"][2026] + q4nci}
E26["ni"] = E26["ebt"] - E26["tax"] - E26["nci"]
E26["opx"] = H["sga"][2026] + H["acqx"][2026] + I["sga_r"] * I["q4_rev"]
E26["cogs"] = E26["rev"] - E26["ebit"] - E26["opx"]
OPX = lambda y: I["sga_r"] * B_["rev"][y] + I["acqc"]
ISR = {}
for lb, unit, fa, fe, fmt in [
    ("營收", "十億美元", lambda y: H["rev"][y], lambda y: B_["rev"][y], N),
    ("營業成本", "十億美元", lambda y: H["cogs"][y], lambda y: B_["rev"][y] - B_["ebit"][y] - OPX(y), N),
    ("毛利", "十億美元", lambda y: H["rev"][y] - H["cogs"][y], lambda y: B_["ebit"][y] + OPX(y), N),
    ("毛利率", "%", lambda y: (H["rev"][y] - H["cogs"][y]) / H["rev"][y], lambda y: (B_["ebit"][y] + OPX(y)) / B_["rev"][y], P1),
    ("營業費用", "十億美元", lambda y: H["sga"][y] + H["acqx"][y], lambda y: OPX(y), N),
    ("營業利益", "十億美元", lambda y: H["ebit"][y], lambda y: B_["ebit"][y], N),
    ("營業利益率", "%", lambda y: H["ebit"][y] / H["rev"][y], lambda y: B_["opm"][y], P1),
    ("其他收入（利息與其他淨額）", "十億美元", lambda y: H["oinc"][y] - H["intx"][y], lambda y: B_["oinc"][y] - B_["iexp"][y], N),
    ("稅前利益", "十億美元", lambda y: H["ebt"][y], lambda y: B_["ebt"][y], N),
    ("所得稅", "十億美元", lambda y: H["tax"][y], lambda y: B_["tax"][y], N),
    ("非控制權益", "十億美元", lambda y: H["nci"][y], lambda y: B_["nci"][y], N),
    ("歸屬母公司淨利", "十億美元", lambda y: H["ni"][y], lambda y: B_["ni"][y], N),
    ("稀釋股數", "十億股", lambda y: H["sh"][y], lambda y: B_["sh"][y], "0.000"),
    ("EPS（稀釋）", "美元", lambda y: H["eps"][y], lambda y: B_["eps"][y], N)]:
    ISR[lb] = r; text(PL, r, 1, lb); text(PL, r, 2, unit)
    for i, y in enumerate(ISY):
        if y <= 2025: v = fa(y)
        elif y == 2026:
            v = {"營收": E26["rev"], "營業成本": E26["cogs"], "毛利": E26["rev"] - E26["cogs"], "毛利率": (E26["rev"] - E26["cogs"]) / E26["rev"], "營業費用": E26["opx"], "營業利益": E26["ebit"], "營業利益率": E26["ebit"] / E26["rev"], "其他收入（利息與其他淨額）": E26["ebt"] - E26["ebit"], "稅前利益": E26["ebt"], "所得稅": E26["tax"],
                 "非控制權益": E26["nci"], "歸屬母公司淨利": E26["ni"], "稀釋股數": I["sh_v"], "EPS（稀釋）": E26["ni"] / I["sh_v"]}[lb]
        else: v = fe(y)
        put(PL, f"{COL(3 + i)}{r}", v, fmt)
    r += 1
text(PL, r, 1, "註：營業費用＝管銷費用＋單列的併購相關費用；FY2026E 第四季與預估年度的管銷費用＝營收 × sga_r（只拆分成本與費用，營業利益由增量利益率推得）。FY2026E 前三季含中國等一次性稅務 3.89 億美元；第四季以第四季營收指引 × 利益率假設、預估年度的利息與稅率估計。"); r += 1
text(PL, r, 1, "核對：標準損益表 營收 − 營業成本 − 營業費用 − 營業利益（應為 0）")
for i, y in enumerate(ISY):
    if y >= 2027: put(PL, f"{COL(3 + i)}{r}", B_["rev"][y] - (B_["rev"][y] - B_["ebit"][y] - OPX(y)) - OPX(y) - B_["ebit"][y], "0.000")
r += 1
text(PL, r, 1, "核對：標準損益表 稅前 − 所得稅 − 非控制權益 − 淨利（應為 0）")
for i, y in enumerate(ISY):
    if y >= 2027: put(PL, f"{COL(3 + i)}{r}", B_["ebt"][y] - B_["tax"][y] - B_["nci"][y] - B_["ni"][y], "0.000")
r += 1
RM.update(PR=PR, SR=SR, ISR=ISR, ISH=ISH, CK=CK, PC=PC, A26R=A26R)

# ───────── DCF ─────────
DC = sheet("DCF")
text(DC, 1, 1, "DCF — 無槓桿自由現金流（FCFF）折現明細（三情境；十億美元）。評價日 2026-12-31；資產負債表日 2026-09-30；2026 第四季現金流另計入淨現金（stub）；各年期中折現。", True)
text(DC, 3, 1, "項目", True)
for i, y in enumerate(YF):
    text(DC, 3, 3 + i, f"FY{y}E", True)
DR = {}; r = 4
for s in SC:
    R = S[s]; d = V["S"][s]; DR[s] = {}
    text(DC, r, 1, f"情境 {s}：DCF 明細", True); DC.cell(r, 1).fill = HDR; r += 1
    for lb, get, f in [("營業利益 EBIT（GAAP）", lambda y: R["ebit"][y], N), ("NOPAT", lambda y: R["nopat"][y], N), ("折舊攤銷", lambda y: R["da"][y], N), ("資本支出", lambda y: R["cx"][y], N),
                       ("營運資金增加", lambda y: R["dnwc"][y], N), ("無槓桿自由現金流 FCFF", lambda y: R["fcff"][y], N),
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
text(VA, 1, 1, "Val — 估值（美元）。目標價＝DCF（情境加權）× tp_w_dcf ＋ Comparable ×（1 − tp_w_dcf）。評等依常設規則；收支關卡未過且評等為買進以上時改為「收支不足」。", True)
text(VA, 2, 1, "Comparable 用公司調整後 EPS（與同業共識前瞻 P/E 同口徑；只排除併購費用與一次性稅務）；DCF 用 GAAP 營業利益（股票薪酬與攤銷都已扣）。")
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
vrow(7, "beta", "β＝(β_u＋beta_adj) ×（1＋（1 − tax_w）× D/E）", [V["beta"]], "0.000", f"本公司自己的 5 年 β（1.28）去槓桿、Blume 調整後的 β_u，依市值 D/E {V['beta_de'].v:.4f} 重新加槓桿（Hamada；算法同 docs/plan/自算產業β_20261105.md）")
vrow(8, "ke", "股權成本 ke＝rf ＋ β × ERP", [V["ke"]], P2, "rf 為美國 10 年期公債殖利率")
vrow(9, "kdat", "稅後債務成本 kd ×（1 − t）", [V["kdat"]], P2)
vrow(10, "wE", "權益占資本 E ÷（E＋D）（市值；D＝債務＋租賃）", [V["wE"]], P2)
vrow(11, "wacc", "WACC", [V["wacc"]], P2, "(E × ke ＋ D × kd ×（1 − t）) ÷ (E ＋ D)＋wacc_adj")
vrow(12, "g", "永續成長率 g＝MIN(g_cap, rf)＋g_adj", [V["g"]], P2)
vrow(13, "ronic", "永續期 RONIC＝WACC＋ronic_sp", [V["ronic"]], P2, "終值再投資率＝g ÷ RONIC")
vrow(14, "pv", "明確期 FCFF 現值", D3("pv_sum"), N, "FY2027–FY2032；明細見 DCF 頁")
vrow(15, "pvtv", "終值現值", D3("pv_tv"), N)
vrow(16, "ev", "企業價值 EV", D3("ev"), N)
vrow(17, "nc", "＋淨現金（現金與短期投資 − 債務 − 租賃 − 非控制權益 − 未付併購價款）", [V["nc"], V["nc"], V["nc"]], N, "資產負債表日 2026-09-30；未付併購價款與 acq27 營收一致計入")
vrow(18, "stub", "＋Stub 期自由現金流（2026 第四季）", [I["stub_fcf"]] * 3, N, "In 頁 stub_fcf（Assumed）")
vrow(19, "ncvd", "淨現金滾到評價日（＝淨現金＋stub 自由現金流 − stub 期股利）", D3("nc_vd"), N)
vrow(20, "sh", "評價用稀釋股數", [I["sh_v"]] * 3, "0.000", "十億股")
vrow(21, "psvd", "DCF 情境每股價值（評價日）", D3("ps_vd"), N)
vrow(22, "ps12", "DCF 情境價值推到 12 個月後（×（1＋ke）^t_tgt − 期間股利）", D3("ps12"), N)
vrow(23, "tvsh", "  其中：終值現值占 EV", D3("tvsh"), P1)
vrow(24, "evebitda", "  隱含終值 EV／EBITDA", [V["S"][s]["tv"] / V["S"][s]["ebitda33"] for s in SC], "0.00", "終值 ÷ FY2033 EBITDA（GAAP 營業利益＋折舊攤銷，各 ×（1＋g））")
vrow(25, "dcf_tp", "DCF 目標價（情境加權）", [V["dcf_tp"]], N, "Σ 情境權重 × 情境價值（已推到 12 個月後）")
text(VA, 27, 1, "0.2 Comparable（市場主流同業前瞻 P/E；名單在看結果前定好：連接器、光纖連接、AI 銅纜、AI 伺服器連接器各一家）", True)
for j, h in enumerate(["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源"], 1):
    text(VA, 28, j, h, True); VA.cell(28, j).fill = HDR
PEERS = [("pe_tel", "TE Connectivity（連接器、汽車與工業）", "TEL"), ("pe_glw", "Corning（光纖與光連接；對 CCS）", "GLW"), ("pe_crdo", "Credo（AI 主動銅纜 AEC）", "CRDO"), ("pe_lotes", "嘉澤（AI 伺服器連接器與插座）", "3533.TW")]
for i, (k, nm, tk) in enumerate(PEERS):
    rr_ = 29 + i; text(VA, rr_, 1, nm); text(VA, rr_, 2, tk); put(VA, f"C{rr_}", I[k], "0.00"); text(VA, rr_, 4, m.rows[IR[k] - 4]["date"]); text(VA, rr_, 5, m.rows[IR[k] - 4]["source"])
vrow(34, "peer_med", "同業前瞻 P/E 中位數", [V["peer_med"]], "0.00", "4 家中位數；缺：Molex（非上市）、鴻騰精密（6088.HK，收盤檔無）、貿聯（3665.TW，收盤檔無）")
vrow(35, "feps", "12 個月後的前瞻 EPS（情境加權；公司調整後）", [V["feps"]], N, f"目標時點＝股價日＋12 個月（{V['tgt_date']}），起算未來 12 個月：FY2027 占 {V['w27']:.1%}、FY2028 占 {V['w28']:.1%}、FY2029 占 {V['w29']:.1%}（按天數，每週換價自動更新）")
vrow(36, "comp", "Comparable 目標價（市場主流同業法）", [V["comp"]], N, "同業中位數 × 前瞻 EPS")
text(VA, 37, 1, "  各情境前瞻 EPS（A／B／C）"); [put(VA, f"{c}37", V["S"][s]["feps"], N) for c, s in zip("BCD", SC)]
text(VA, 39, 1, "0.5 相對倍數調整（tools/relative_multiple.py 同法；本公司不在 tools/data/fwd_mult_hist.csv，不調整）", True)
text(VA, 40, 1, "本公司 10 年中位數（納入值）"); text(VA, 40, 2, "無資料（tools/data/fwd_mult_hist.csv 未收 APH）"); VR["own10"] = 40
vrow(41, "h10p", "同業 10 年中位數的中位數（只作對照；有 7 年以上資料的同業只有 Corning）", [I["h10_glw"]], "0.00", "TEL、嘉澤不在資料檔；Credo 只有 5 年")
vrow(42, "rm", "相對倍數調整係數", [V["rm"]], "0.000", "本公司資料不足 → 係數 1（工具規則）")
vrow(43, "comp_adj", "Comparable 目標價（相對倍數調整後）", [V["comp_adj"]], N, "＝Comparable 目標價 × 係數；加權目標價使用本列")
text(VA, 44, 1, "0.3 結論", True)
for j, h in enumerate(["項目", "數值", "", "", "說明"], 1):
    text(VA, 45, j, h, True); VA.cell(45, j).fill = HDR
vrow(46, "tp", "目標價（DCF 與 Comparable 加權）", [V["tp"]], N, "tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable")
vrow(47, "cons", "市場共識目標價", [I["cons_tp"]], N, "stockanalysis：19 位分析師平均 105.79（中位數 107），頁面日期 2026-12-01")
vrow(48, "up", "上檔空間：加權目標價", [V["up"]], P1, f"現價＝In 頁 px（{PXD} 收盤）")
vrow(49, "up_comp", "上檔空間：Comparable 目標價（未調整）", [V["up_comp"]], P1, "市場主流同業法")
vrow(50, "gate", "收支關卡（FY2026–FY2030 FCFF − 稅後淨利息 − 股利，情境 B；十億美元）", [O["gateB"]], N, "2026 為前三季實績＋第四季估計；≥ 0 為通過")
vrow(51, "rate", "投資建議", [V["rate"]], None, "上檔 >50% 強力買進、>25% 買進、下檔 >25% 放空、>50% 強力放空，其餘中立；收支關卡未過且買進以上＝收支不足")
vrow(52, "px", f"現價（{PXD} 收盤）", [I["px"]], N)
vrow(53, "pe_own", "本公司前瞻 P/E（stockanalysis 共識）", [I["pe_own"]], "0.00")
vrow(54, "pe27", "現價 ÷ FY2027／FY2028 調整後 EPS（情境 B）", [I["px"] / S["B"]["eps_adj"][2027], I["px"] / S["B"]["eps_adj"][2028]], "0.00", "B 欄 FY2027、C 欄 FY2028")
vrow(55, "w_sum", "核對：情境權重合計 − 1（應為 0）", [I["tp_wA"] + I["tp_wB"] + I["tp_wC"] - 1], "0.000")
RM["VR"] = VR

# ───────── RevDCF ─────────
RVs = sheet("RevDCF")
text(RVs, 1, 1, "RevDCF — 反向 DCF（情境 B）：現價要成立，哪一項要變成多少（每次只改一項，程式二分法反解：評價日每股價值＝現價）。", True)
text(RVs, 2, 1, "反解值由 model_amphenol.py 求出後寫入本頁（數值格）；核對列為代回模型重算的殘差。")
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
    ("ir", "現價隱含的營收倍數", REV["i_revk"], "0.000", "FY2027–FY2032 營收同乘一個倍數（營業利益依增量利益率跟著變）"),
    ("iev", "EV 需放大為模型的倍數", REV["ev_k"], "0.000", "＝（現價 × 股數 − 淨現金滾到評價日）÷ 模型 EV")], 5):
    RVR[k] = i; text(RVs, i, 1, lb); put(RVs, f"B{i}", v if isinstance(v, X) else w(v), f); text(RVs, i, 3, note)
text(RVs, 15, 1, "(a) 營業利益率與營收只調整 FY2027–2032 年；之前年度與資產負債表不動。")
RM["RV"] = RVR

# ───────── Recon ─────────
RC = sheet("Recon")
text(RC, 1, 1, "Recon — 對帳：模型（情境 B）對公司指引與市場共識（都是 Interested-party，只作對照）。", True)
for j, h in enumerate(["項目", "對照值", "對照來源", "單位", "模型（情境 B）", "差距（模型 ÷ 對照 − 1）"], 1):
    text(RC, 3, j, h, True); RC.cell(3, j).fill = HDR
RCR = {}
for i, (lb, ref, src, u, mv) in enumerate([
    ("FY2026 營收 vs 公司指引", I["co_rev26"], "2026 Q3 新聞稿", "十億美元", S["B"]["rev"][2026]),
    ("FY2026 EPS vs 公司指引（調整後）", I["co_eps26"], "2026 Q3 新聞稿", "美元", S["B"]["eps_adj"][2026]),
    ("FY2026 EPS vs 共識（調整後）", I["cons_eps26"], "stockanalysis 2026-12-01", "美元", S["B"]["eps_adj"][2026]),
    ("FY2027 營收 vs 共識", I["cons_rev27"], "Yahoo Finance 2026-12-23", "十億美元", S["B"]["rev"][2027]),
    ("FY2027 EPS vs 共識（調整後）", I["cons_eps27"], "Yahoo Finance 2026-12-23", "美元", S["B"]["eps_adj"][2027]),
    ("FY2027 EPS 情境 A vs 共識（調整後）", I["cons_eps27"], "Yahoo Finance 2026-12-23", "美元", S["A"]["eps_adj"][2027]),
    ("FY2027 營收 vs 第三季訂單年化（122 億 × 4；差距＝兌現率 − 1）", I["ord_q3"] * 4, "2026 Q3 新聞稿", "十億美元", S["B"]["rev"][2027]),
    ("FY2028 營收 vs 共識", I["cons_rev28"], "MarketScreener（頁面日期不明）", "十億美元", S["B"]["rev"][2028]),
    ("FY2028 EPS vs 共識（GAAP）", I["cons_eps28"], "MarketScreener（頁面日期不明）", "美元", S["B"]["eps"][2028])], 4):
    RCR[lb] = i; text(RC, i, 1, lb); put(RC, f"B{i}", ref, N); text(RC, i, 3, src); text(RC, i, 4, u); put(RC, f"E{i}", mv, N); put(RC, f"F{i}", mv / ref - 1, P1)
r = 14
text(RC, r, 1, "AI 量級（情境 B）", True); r += 1
text(RC, r, 1, "2026 第四季 AI 營收年化（第三季 IT datacom 48% × 營收，第四季再增中個位數 × 四分之三 × 4）÷ 模型 FY2027 AI 營收"); put(RC, f"B{r}", I["q4_rev"] * 0.48 * 0.75 * 4 / S["B"]["ai"][2027], "0.000"); RCR["ai_q4"] = r
text(RC, r, 3, "常數 0.48、0.75 取自法說（只作量級對照，不進模型）"); r += 1
for y in (2027, 2029):
    text(RC, r, 1, f"FY{y} AI 營收 ÷ AI IT 資本支出（日曆年）"); put(RC, f"B{r}", S["B"]["ai"][y] / O["cy"][y], "0.000%"); put(RC, f"E{r}", O["cy"][y], N); text(RC, r, 3, "E 欄＝AI IT 資本支出（十億美元，Siliconomics）"); r += 1
text(RC, r, 1, "FY2026 AI 營收 ÷ AI IT 資本支出（校準年）"); put(RC, f"B{r}", O["ai26"] / O["cy"][2026], "0.000%"); r += 1
text(RC, r, 1, "FY2029 AI 營收 ÷ FY2026（情境 A／B／C 見 B／C／D 欄）")
for c, s in zip("BCD", SC):
    put(RC, f"{c}{r}", S[s]["ai"][2029] / O["ai26"], "0.000")
RCR["ai29"] = r; r += 1
text(RC, r, 1, "FY2029 非 AI 營收 ÷ FY2026（情境 A／B／C）")
for c, s in zip("BCD", SC):
    put(RC, f"{c}{r}", S[s]["nonai"][2029] / S[s]["nonai"][2026], "0.000")
RCR["nai29"] = r; r += 1
RM["RCR"] = RCR

# ───────── Sens ─────────
SE = sheet("Sens")
text(SE, 1, 1, f"Sens — 敏感度（整本重算 {SJ['n']} 案；每案改所列輸入後由程式從頭重算三情境、DCF、Comparable 與評等）。基準加權目標價 {V['tp'].v:,.2f} 美元；FY2028 EPS 為情境 B 的調整後 EPS。快照 amphenol/data/sens_v01.json。", True)
text(SE, 2, 1, f"改變評等的案數：{SJ['n_flip']}（見 G 欄）。幅度（×0.85、−3pt 等）是測試設定；單一輸入的低／高讀 In 頁 D、F 欄。")
for j, h in enumerate(["案例", "設定", "加權目標價", "相對基準", "FY2028 EPS（情境 B，調整後）", "FY2028 EPS 相對基準", "投資建議", "類別", "DCF 目標價", "Comparable"], 1):
    text(SE, 3, j, h, True); SE.cell(3, j).fill = HDR
text(SE, 4, 1, "基準"); put(SE, "C4", V["tp"], N); put(SE, "E4", S["B"]["eps_adj"][2028], N); put(SE, "G4", V["rate"], None)
r = 5; SE_ROWS = []
for o in SJ["cases"]:
    side = {"低": "（低）", "高": "（高）", "單": ""}[o["side"]]
    text(SE, r, 1, (re.sub(r"\s+\S*／\S*$", "", o['group']) + " " + o['setting'] if o['side'] != '單' else o['group']).strip()); text(SE, r, 2, o["group"] + side)
    for c, k, f in (("C", "tp", N), ("D", "rel", P1), ("E", "eps28", N), ("F", "eps_rel", P1), ("I", "dcf", N), ("J", "comp", N)):
        SE[f"{c}{r}"] = o[k]; SE[f"{c}{r}"].number_format = f
    text(SE, r, 7, o["rate"]); text(SE, r, 8, o["kind"]); SE_ROWS.append(r); r += 1
SE_END = r - 1
r += 1
text(SE, r, 1, "讀法：相對基準＝該案加權目標價 ÷ 基準 − 1；FY2028 EPS 相對基準＝該案情境 B FY2028 調整後 EPS ÷ 基準 − 1。估值類案例不影響 EPS。"); r += 2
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
_alt = [o for o in SJ["cases"] if o["group"].startswith("產業部署 GW 改用另一側讀數")][0]
CO = sheet("Coord")
text(CO, 1, 1, f"Coord — 讀取的上游層級（AI 算力：Siliconomics {SILV} 快照、markets/network v0.2.3 成品；只讀）", True)
text(CO, 3, 1, "讀取項目：SIF_DeployGW_Base（CY2026–CY2029 部署 GW）、SIF_ITCapexPerGW（每 GW AI IT 資本支出）→ In 頁 gw_*、cgw_*；網通模型 Mkt 頁「銅」÷「AI IT 資本支出」→ cuint_*。建置時逐值核對。")
text(CO, 4, 1, "用途：AI 營收＝AI IT 資本支出 ×〔銅互連強度 × 轉光折減 × 銅份額 ＋ 其他 AI 內容比〕。份額與內容比以 2026 年校準，是本模型假設（Assumed），不是上游的值。網通模型的 AI IT 資本支出 CY2028–CY2029 高於 Siliconomics v0.25，所以只讀它的「強度」（比例），不讀金額。")
text(CO, 5, 1, f"另一側讀數（Wattonomics 換算，SIF_DeployGW_AltRatio）：本版不做兩讀數目標價，只列為 Sens 一案（AI 營收 FY2027–FY2032 × 讀數比 ÷ 2026 讀數比）：加權目標價 {_alt['tp']:,.2f}（{pc(_alt['rel'])}），{_alt['rate']}。")
text(CO, 6, 1, "非 AI 終端市場（國防、航太、工業、汽車、行動裝置、通訊網路）用公司揭露與成長假設，未讀實體 AI 地圖或其他層級。")

# ───────── Sources ─────────
SO = sheet("Sources")
text(SO, 1, 1, "來源（公司申報＝Verified；公司說法、券商、資料商、媒體＝Interested-party）", True)
for i, (a_, b_) in enumerate([
    ("Amphenol FY2025 10-K（2026-02-11）", "https://www.sec.gov/Archives/edgar/data/820313/000110465926013549/aph-20251231x10k.htm"),
    ("Amphenol 2026 第三季 10-Q（2026-10-30）", "https://www.sec.gov/Archives/edgar/data/820313/000110465926120646/aph-20260930x10q.htm"),
    ("Amphenol 2026 第三季財報新聞稿（8-K Ex-99.1，2026-10-28）", "https://www.sec.gov/Archives/edgar/data/820313/000110465926119421/aph-ex99d1.htm"),
    ("Amphenol 2025 第四季財報新聞稿（8-K Ex-99.1，2026-01-28）", "https://www.sec.gov/Archives/edgar/data/820313/000110465926007259/aph-20260128xex99d1.htm"),
    ("CommScope CCS 收購完成 8-K（2026-01-12）", "https://www.sec.gov/Archives/edgar/data/820313/000110465926002737/tm262701d1_ex99-1.htm"),
    ("SEC XBRL companyfacts（CIK 820313）", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000820313.json"),
    ("2026 第三季法說逐字稿（Motley Fool）", "https://www.fool.com/earnings/call-transcripts/2026/10/28/amphenol-aph-q3-2026-earnings-call-transcript/"),
    ("StockStory：第三季法說摘要（AI 約占 IT datacom 四分之三）", "https://stockstory.org/us/stocks/nyse/aph/news/earnings-call/aph-q3-deep-dive-ai-demand-and-acquisitions-drive-exceptional-growth-and-outlook"),
    ("stockanalysis：APH 統計與預測頁", "https://stockanalysis.com/stocks/aph/statistics/ ；https://stockanalysis.com/stocks/aph/forecast/"),
    ("stockanalysis：同業統計頁（TEL、GLW、CRDO、3533.TW）", "https://stockanalysis.com/stocks/<代號>/statistics/ ；https://stockanalysis.com/quote/tpe/3533/statistics/"),
    ("Yahoo Finance：APH 分析師預估（2027 年共識）", "https://ca.finance.yahoo.com/quote/APH/analysis"),
    ("MarketScreener：APH 2028 年共識", "https://uk.marketscreener.com/quote/stock/AMPHENOL-CORPORATION-209228232/finances/"),
    (f"Siliconomics {SILV} 快照", f"siliconomics/data/{SNAPF}"),
    ("AI 網通市場模型 v0.2.3", "markets/network/dist/20261026_AI網通市場模型_v0.2.3.xlsx"),
    ("收盤價", "markets/invest_map/data/closes_extra_20261221_b1.csv"),
    ("美國 10 年期公債殖利率", "home.treasury.gov Daily Treasury Par Yield Curve Rates（2026-12-18）")], 3):
    text(SO, i, 1, a_); text(SO, i, 2, b_)

# ───────── 寫入公式 ─────────
for ws, addr, x, fmt, first in REC:
    if first and x.op == "c":
        ws[addr] = x.v
    elif first and x.op == "in":
        ws[addr] = x.v; ws[addr].font = BLUE
    elif first:
        ws[addr] = "=" + x.expr()
    else:
        ws[addr] = "=" + x.ref
    if fmt: ws[addr].number_format = fmt
EXP = {f"{ws.title}!{addr}": x.v for ws, addr, x, fmt, first in REC}
if A.expected: json.dump(EXP, open(A.expected, "w", encoding="utf-8"), ensure_ascii=False)
RM["VER"] = VER
if A.rowmap: json.dump(RM, open(A.rowmap, "w", encoding="utf-8"), ensure_ascii=False)

# ───────── README（文字；數字取自程式值）─────────
SBv, SA, SCc = S["B"], S["A"], S["C"]
_cs = lambda pre: [o for o in SJ['cases'] if o['group'].startswith(pre)][0]
top3 = sorted([g for g in groups.items() if all(x["kind"] != "估值" for x in g[1].values())], key=lambda kv: -max(abs(x["rel"]) for x in kv[1].values()))[:3]
flat = _cs("AI IT 資本支出 2027 年起持平"); own = _cs("同業比較法：改用本公司現價前瞻")
_rt = lambda v: rating(v / I["px"].v - 1)
README = [
    f"Amphenol（APH）個股模型 {VER}（{VDATE}；現價 {PXD} 收盤 {I['px'].v:.2f} 美元）— 加權目標價 {f2(V['tp'].v)} 美元、上檔 {pc(V['up'].v)}，{V['rate'].v}。DCF {f2(V['dcf_tp'].v)}、Comparable {f2(V['comp_adj'].v)}。讀 Siliconomics {SILV}（部署 GW、每 GW IT 資本支出）與 AI 網通模型 v0.2.3（銅互連強度）。",
    "命題與核心問題",
    f"(1) 對上投資主軸：網通與互連屬「靠出貨量」的硬體段，12-15 方向表為偏空。Amphenol 的 AI 營收（2026E 約 {f2(O['ai26'].v)} 十億美元，占營收 {SBv['ai_sh'][2026].v * 100:.0f}%）＝AI 機櫃的銅背板與線纜匣、電源與光纖連接，隨 AI IT 資本支出等比例變動；其餘約 {100 - SBv['ai_sh'][2026].v * 100:.0f}% 是國防、航太、工業、汽車、行動裝置與通訊網路（含 2026-01 完成收購的 CommScope CCS，2026 營收約 {I['ccs_26'].v:.1f} 十億美元）。核心問題：AI 機櫃銅互連在 CPO 普及前的量與份額，以及 AI 出貨放慢時非 AI 分部撐不撐得住。",
    f"(2) 市場怎麼定價、模型認為的營運現實差在哪：現價是共識前瞻 P/E {I['pe_own'].v:.1f} 倍，高於 4 家同業中位數 {V['peer_med'].v:.1f} 倍；反向 DCF 要 WACC {REV['i_wacc'] * 100:.1f}%（模型 {V['wacc'].v * 100:.1f}%）才成立。2027 年模型與共識接近：第三季訂單 {I['ord_q3'].v:.1f} 十億美元年化、打 5% 折扣，基準 FY2027 營收 {f2(SBv['rev'][2027].v)}（共識 {f2(I['cons_rev27'].v)}）、調整後 EPS {SBv['eps_adj'][2027].v:.2f}（共識 {I['cons_eps27'].v:.2f}）。差在 2028 年以後：Siliconomics 的 AI IT 資本支出 CY2028 只增 {(O['cy'][2028].v / O['cy'][2027].v - 1) * 100:.0f}%、CY2029 再減 {(1 - O['cy'][2029].v / O['cy'][2028].v) * 100:.0f}%，基準 FY2028 營收年增 {SBv['rev_g'][2028].v * 100:.0f}%，共識約 +15%（FY2028 營收比共識低 {(1 - SBv['rev'][2028].v / I['cons_rev28'].v) * 100:.0f}%）。銅份額 2028 年起每年少 5 個百分點是 [Assumed]，沒有公開數字。非 AI 部分基準 FY2027 年增 {(SBv['nonai'][2027].v / SBv['nonai'][2026].v - 1) * 100:.1f}%（含已簽約併購）、之後約 {(SBv['nonai'][2029].v / SBv['nonai'][2028].v - 1) * 100:.1f}%：能把營收撐在高點附近，撐不起約 22 倍的本益比。",
    f"(3) 上檔空間：DCF {f2(V['dcf_tp'].v)}、同業法 {f2(V['comp_adj'].v)}，各半得 {f2(V['tp'].v)}（{pc(V['up'].v)}），{V['rate'].v}。同業法改用本公司現價倍數 {I['pe_own'].v:.1f} 倍時，加權目標價是 {f2(own['tp'])}（{pc(own['tp'] / I['px'].v - 1)}），{own['rate']}。兩種方法不一致：只看 DCF 是{_rt(V['dcf_tp'].v)}（{pc(V['dcf_tp'].v / I['px'].v - 1)}），只看同業法是{_rt(V['comp_adj'].v)}（{pc(V['comp_adj'].v / I['px'].v - 1)}）。AI IT 資本支出 2027 年起持平在 2026 年的極端案是 {f2(flat['tp'])}（{pc(flat['tp'] / I['px'].v - 1)}）。",
    "重點觀察",
    f"1. 2026E 營收 {f2(O['rev26'].v)}（年增 {(O['rev26'].v / H['rev'][2025].v - 1) * 100:.0f}%）：IT datacom {f2(O['it26'].v)}（公司說「超過一倍」），其中 AI 約 {f2(O['ai26'].v)}；CommScope CCS 約 {I['ccs_26'].v:.1f}（約一半是 IT datacom）。",
    f"2. AI 營收基準 FY2027 {f2(SBv['ai'][2027].v)}、FY2028 {f2(SBv['ai'][2028].v)}、FY2029 {f2(SBv['ai'][2029].v)}；樂觀 FY2029 {f2(SA['ai'][2029].v)}、保守 {f2(SCc['ai'][2029].v)}。銅份額 2026 校準為 AI 銅互連市場的 {O['shcu'].v * 100:.1f}%（Assumed）。",
    f"3. 非 AI 營收基準 FY2026→FY2029 {f2(SBv['nonai'][2026].v)} → {f2(SBv['nonai'][2029].v)}；AI 占營收 {SBv['ai_sh'][2026].v * 100:.0f}% → {SBv['ai_sh'][2029].v * 100:.0f}%。",
    f"4. 收支關卡（FY2026–FY2030，情境 B）：{f2(O['gateB'].v)} 十億美元，通過（評等為放空，關卡不影響評等）。",
    f"5. 敏感度 {SJ['n']} 案中 {SJ['n_flip']} 案改變評等；營運面最大三項：{'、'.join(g for g, _ in top3)}。",
    "決策紀錄",
    "D1（2026-12-21）：同業名單在看結果前依業務重疊定為 4 家（TE Connectivity、Corning、Credo、嘉澤）；收盤檔沒有鴻騰精密、貿聯，Molex 非上市。本公司不在 tools/data/fwd_mult_hist.csv，不做相對倍數調整。",
    "D2（2026-12-21）：營收以終端市場推（公司以終端市場給指引），三分部只列實績：IT datacom 同時出現在三個分部、公司沒有揭露交叉表。",
    "D3（2026-12-21）：AI 營收拆成銅高速互連與其他 AI 內容；銅讀網通模型的強度（÷ AI IT 資本支出），金額讀 Siliconomics（網通模型的 2028–2029 金額已過時）。",
    "D4（2026-12-25，v0.2）：(a) β 由借用的光通訊組改成本公司自己的 β（1.449 → 1.134）；(b) 第三季訂單 122 億美元接進 2027 年營收（年化 × 0.95）；(c) 2027 年共識 EPS 由 3.51 更正為 3.68；(d) 銅份額與轉光折減改由網通模型的平台組合與光學占比推算，標 Assumed。(e) Credo 前瞻 P/E 改用未來 12 個月 EPS；「不含 Credo」仍列在 Sens。(f) 同業法改用股價日＋12 個月起算的未來 12 個月盈餘。細節見 amphenol/README.md。",
    "整合待辦（由主持者整合；本版沒有改共用檔）：見 amphenol/README.md 最後一節。",
]
for i, t in enumerate(README, 1):
    RD.cell(i, 1, t)
RD["A1"].font = BOLD
RD.column_dimensions["A"].width = 160
wb.save(A.out)
print("寫出", A.out, "公式／數值格", len(REC))
