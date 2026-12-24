# Celestica（CLS）個股模型 v0.2 建置：把 model_celestica.py 的推導量寫成活頁簿（每個計算格都是公式，引用 In 頁具名輸入），
# 再由 LibreOffice 重算存檔（make_v01.sh）。同時寫出 expected.json（程式值），check_celestica.py 比對「成品值＝程式值」。
# 用法：python3 celestica/build_celestica.py raw.xlsx expected.json rowmap.json --sens celestica/data/sens_v01.json
import json, os, re, sys, argparse, csv as _csv
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from model_celestica import Model, X, w, YF, SC, SUM, PE, upstream_versions
UV = upstream_versions()   # 現行上游版本（文字與核對都讀它，不寫死）
_v = lambda t: t.replace("v0.24", UV["sil"]).replace("20261026_AI網通市場模型_v0.2.3.xlsx", UV["nwf"]).replace("v0.2.3", UV["nw"]) if isinstance(t, str) else t

ap = argparse.ArgumentParser(); ap.add_argument("out"); ap.add_argument("expected", nargs="?"); ap.add_argument("rowmap", nargs="?"); ap.add_argument("--sens", required=True)
A = ap.parse_args()
VER, VDATE = "v0.2", "2026-12-25"
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(HERE)
m = Model(); O = m.run(); I, H, S, V = O["I"], O["H"], O["S"], O["V"]
PXD = next(r["date"] for r in m.rows if r["name"] == "px")
SJ = json.load(open(A.sens, encoding="utf-8"))
REV = m.reverse()
COORD_RUN = os.environ.get("COORD_RUN") == "1"   # tools/coord/alt_run.py 的兩次建置（現行、另一側）：另一側建置的目標價本來就與快照不同，不檢查
if not COORD_RUN:
    assert abs(SJ["base"]["tp"] - V["tp"].v) < 1e-9, "敏感度快照與現行模型不一致：請 SENS=1 重跑"
    assert all(m.base[f"wta_{y}"] == 1.0 for y in (27, 28, 29)), "正式建置的 wta_27／28／29 應為 1（現行讀數）"
sys.path.insert(0, os.path.join(ROOT, "siliconomics")); sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import reader as SIL  # noqa: E402
import coord as COORD  # noqa: E402
# 上游核對（只讀）：Siliconomics 快照、網通模型交換器強度
SNAP = json.load(open(os.path.join(ROOT, "siliconomics", "data", UV["silf"]), encoding="utf-8"))["names"]
for i, y in enumerate(range(2026, 2030)):
    assert abs(m.base[f"aic_{y}"] - SNAP["SIF_AIITCapex_Base"][i]) < 1e-9, y
    assert abs(m.base[f"u_tpu_{y}"] - SNAP["SIF_UnitsPlat_tpu"][i + 1]) < 1e-12 and abs(m.base[f"u_oth_{y}"] - SNAP["SIF_UnitsPlat_oth"][i + 1]) < 1e-12, y
    assert abs(m.base[f"ucoef_{y}"] - SNAP["SIF_UnitsCoef_Base"][i + 1]) < 1e-12, y
assert m.base["it_tpu"] == SNAP["SIF_it_TPU"] and m.base["it_asic"] == SNAP["SIF_it_ASIC"]
_nw = openpyxl.load_workbook(os.path.join(ROOT, "markets", "network", "dist", UV["nwf"]), data_only=True)["Mkt"]
for j, y in enumerate(range(2026, 2030)):
    assert abs(m.base[f"swint_{y}"] - _nw.cell(17, 3 + j).value / _nw.cell(27, 3 + j).value) < 1e-12, y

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
    ws.cell(r, c, _v(v))
    if bold: ws.cell(r, c).font = BOLD
COL = lambda i: openpyxl.utils.get_column_letter(i)
RM = {}
N = "#,##0.00"; P1 = "0.0%"; P2 = "0.00%"
f2 = lambda v: f"{v:,.2f}"; pc = lambda v: f"{v * 100:+.1f}%"

RD = sheet("README")
# ───────── In ─────────
IN = sheet("In")
text(IN, 1, 1, "In — 輸入（基準欄 E；敏感度低 D、高 F）。金額：十億美元（US$B）；每股：美元；曆年制。資料來源：celestica/data/inputs/in.csv（一個輸入一列，本頁由程式寫出）。", True)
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
text(HI, 1, 1, "Hist — 損益、分部與現金流實績（FY2023–FY2025；2026 欄＝前三季；US GAAP；十億美元）。來源逐列見 G 欄；資料檔 celestica/data/facts_celestica.csv。", True)
HY = [2023, 2024, 2025, 2026]
for j, h in enumerate(["項目", "單位", "FY2023A", "FY2024A", "FY2025A", "2026 前三季A", "來源"], 1):
    text(HI, 3, j, h, True); HI.cell(3, j).fill = HDR
lab = {}
for r in _csv.DictReader(open(os.path.join(HERE, "data", "facts_celestica.csv"), encoding="utf-8")):
    lab.setdefault(r["name"], (r["label"], r["unit"], r["source"]))
HR = {}; rr = 4
for n, (lb, u, src) in lab.items():
    HR[n] = rr; text(HI, rr, 1, lb); text(HI, rr, 2, u); text(HI, rr, 7, src)
    for i, y in enumerate(HY):
        if y in H[n]: put(HI, f"{COL(3 + i)}{rr}", H[n][y], "0.0000" if u == "十億股" else N)
    rr += 1
rr += 1
def hchk(label, f, ys):
    global rr
    text(HI, rr, 1, label)
    for y in ys:
        put(HI, f"{COL(3 + HY.index(y))}{rr}", f(y), "0.000")
    rr += 1
hchk("核對：Networking＋Compute & Storage＋ATS − 營收（應為 0）", lambda y: H["net"][y] + H["cs"][y] + H["ats"][y] - H["rev"][y], HY)
hchk("核對：CCS＋ATS 分部利益 − 調整後營業利益（應為 0）", lambda y: H["ccs_oi"][y] + H["ats_oi"][y] - H["ebit_adj"][y], HY)
hchk("核對：營收 − 營業成本 − 管銷 − 研發 − 攤銷 − 重組 − 營業利益（應為 0）", lambda y: H["rev"][y] - H["cogs"][y] - H["sga"][y] - H["rnd"][y] - H["amort"][y] - H["restr"][y] - H["ebit"][y], HY)
hchk("核對：營業利益 − 財務成本 − 雜項 − 稅前利益（應為 0）", lambda y: H["ebit"][y] - H["fin"][y] - H["misc"][y] - H["ebt"][y], HY)
hchk("核對：稅前利益 − 所得稅 − 淨利（應為 0）", lambda y: H["ebt"][y] - H["tax"][y] - H["ni"][y], HY)
text(HI, rr + 1, 1, "分部利益率與毛利率（Derived）", True); rr += 2
for k, lb in (("ccs", "CCS 分部利益率"), ("ats", "ATS 分部利益率")):
    text(HI, rr, 1, lb)
    for i, y in enumerate(HY):
        put(HI, f"{COL(3 + i)}{rr}", H[k + "_oi"][y] / (H["net"][y] + H["cs"][y] if k == "ccs" else H["ats"][y]), P1)
    HR[k + "_m"] = rr; rr += 1
text(HI, rr, 1, "毛利率")
for i, y in enumerate(HY):
    put(HI, f"{COL(3 + i)}{rr}", (H["rev"][y] - H["cogs"][y]) / H["rev"][y], P1)
rr += 1
text(HI, rr, 1, "資本支出占營收")
for i, y in enumerate(HY):
    put(HI, f"{COL(3 + i)}{rr}", H["capex"][y] / H["rev"][y], P1)
rr += 1
RM["HR"] = HR

# ───────── PL ─────────
PL = sheet("PL")
text(PL, 1, 1, "PL — 三情境損益與推導（十億美元；每股：美元）。FY2025A 為實績，FY2026E＝前三季實績＋第四季指引（三情境相同），FY2027E 起為預估。營收＝CCS（Networking：AI 交換器＋其他；Compute & Storage：AI 客製 ASIC 運算平台＋儲存）＋ATS。", True)
text(PL, 2, 1, "AI 交換器營收＝AI IT 資本支出（Siliconomics）× 交換器強度（網通模型）× Celestica 交換器份額；AI 運算平台營收＝ASIC 系統市場（Siliconomics TPU 與其他 ASIC 顆數 × 每顆 IT 資本支出 × 基準顆數係數）× Celestica 份額。份額以 2026 年校準（AI 占 Networking 85%、占 Compute & Storage 80%，皆 Assumed）。調整後營業利益＝兩分部利益（公司口徑）；GAAP 再扣股票薪酬、攤銷與重組。")
PY = [2025, 2026] + YF
PC = {y: COL(3 + i) for i, y in enumerate(PY)}
text(PL, 4, 1, "情境／項目", True); text(PL, 4, 2, "單位", True)
for y in PY:
    text(PL, 4, 3 + PY.index(y), f"FY{y}{'A' if y <= 2025 else 'E'}", True)
SUMM = [("營收", "rev", N), ("AI（交換器＋客製 ASIC 運算平台）", "ai", N), ("CCS：Networking", "net", N), ("CCS：Compute & Storage", "cs", N), ("ATS", "ats", N),
        ("AI 占營收", "ai_sh", P1), ("調整後營業利益率", "opm_adj", P1), ("營業利益率（GAAP）", "opm", P1), ("EPS（GAAP 稀釋）", "eps", N), ("non-GAAP EPS（公司調整後）", "eps_adj", N)]
SUM0 = 5; SUMH = len(SUMM) + 2
DER0 = SUM0 + 3 * SUMH + 2
DER = [("AI IT 資本支出（日曆年；Siliconomics）", "cyv", N), ("AI 交換器強度（網通模型；÷ AI IT 資本支出）", "swi", "0.000%"), ("AI 交換器市場", "swmv", N),
       ("Celestica 交換器份額 ÷ 2026 年", "swk", "0.000"), ("Celestica 占 AI 交換器市場", "shsw", P1), ("AI 交換器營收", "nai", N),
       ("ASIC 系統市場（TPU＋其他 ASIC；Siliconomics）", "asmv", N), ("Celestica ASIC 系統份額 ÷ 2026 年", "cpk", "0.000"), ("Celestica 占 ASIC 系統市場", "shas", P1), ("AI 客製 ASIC 運算平台營收", "cai", N),
       ("Networking 其他（電信、企業網通等）", "noth", N), ("儲存", "stor", N), ("CCS：Networking", "net", N), ("CCS：Compute & Storage", "cs", N), ("CCS 合計", "ccs", N), ("ATS", "ats", N),
       ("營收", "rev", N), ("營收年增", "rev_g", P1), ("AI 營收合計", "ai", N), ("AI 占營收", "ai_sh", P1),
       ("CCS 分部利益率", "mccs", P2), ("ATS 分部利益率", "mats", P2), ("調整後營業利益（兩分部利益）", "ebit_adj", N), ("調整後營業利益率", "opm_adj", P1),
       ("營業利益（GAAP；扣股票薪酬、攤銷、重組）", "ebit", N), ("營業利益率（GAAP）", "opm", P1), ("淨財務成本", "nfin", N), ("稅前利益", "ebt", N), ("所得稅", "tax", N),
       ("淨利", "ni", N), ("調整後淨利", "ni_adj", N), ("稀釋股數", "sh", "0.0000"), ("EPS（GAAP 稀釋）", "eps", N), ("non-GAAP EPS（公司調整後）", "eps_adj", N),
       ("折舊攤銷", "da", N), ("資本支出", "cx", N), ("營運資金增加", "dnwc", N), ("NOPAT", "nopat", N), ("無槓桿自由現金流 FCFF", "fcff", N), ("收支（FCFF − 稅後淨財務成本；不配息）", "gate", N)]
MKT = {s: {"cyv": O["cyS"][s], "asmv": O["asmS"][s], "swmv": O["swmS"][s]} for s in SC}   # 情境 B、C 的產業量含兩讀數係數 wta（現行＝1）
PR = {}
r = DER0
for s in SC:
    PR[s] = {}
    text(PL, r, 1, f"情境 {s}：推導（{'樂觀' if s == 'A' else '基準' if s == 'B' else '保守'}）", True); PL.cell(r, 1).fill = HDR; r += 1
    R = S[s]
    for lb, k, f in DER:
        PR[s][k] = r; text(PL, r, 1, lb)
        for y in [2026] + YF:
            if k in MKT[s]: put(PL, f"{PC[y]}{r}", MKT[s][k][y], f)
            elif k == "swi": put(PL, f"{PC[y]}{r}", I[f"swint_{min(y, 2029)}"], f)
            elif y in R[k]: put(PL, f"{PC[y]}{r}", R[k][y], f)
        r += 1
    r += 1
for s in SC:
    j = PR[s]; c = PC[2025]
    put(PL, f"{c}{j['rev']}", H["rev"][2025], N); put(PL, f"{c}{j['net']}", H["net"][2025], N); put(PL, f"{c}{j['cs']}", H["cs"][2025], N); put(PL, f"{c}{j['ats']}", H["ats"][2025], N)
    put(PL, f"{c}{j['ebit_adj']}", H["ebit_adj"][2025], N); put(PL, f"{c}{j['ebit']}", H["ebit"][2025], N)
    put(PL, f"{c}{j['eps']}", H["eps"][2025], N); put(PL, f"{c}{j['eps_adj']}", H["eps_adj"][2025], N); put(PL, f"{c}{j['sh']}", H["sh"][2025], "0.0000")
    put(PL, f"{c}{j['ni']}", H["ni"][2025], N); put(PL, f"{c}{j['da']}", H["da"][2025], N); put(PL, f"{c}{j['cx']}", H["capex"][2025], N)
    put(PL, f"{c}{j['opm_adj']}", H["ebit_adj"][2025] / H["rev"][2025], P1); put(PL, f"{c}{j['opm']}", H["ebit"][2025] / H["rev"][2025], P1)
    put(PL, f"{PC[2026]}{j['gate']}", O["gate26"], N)
# 摘要
r = SUM0; SR = {}
for s in SC:
    SR[s] = {}
    text(PL, r, 1, f"情境 {s}", True); PL.cell(r, 1).fill = KEY
    text(PL, r, 2, "樂觀" if s == "A" else "基準" if s == "B" else "保守"); r += 1
    for lb, k, f in SUMM:
        SR[s][k] = r; text(PL, r, 1, lb); text(PL, r, 2, "%" if f == P1 else "美元" if "EPS" in lb else "十億美元")
        for y in PY:
            if y >= 2026:
                if k == "opm" and y == 2026: continue
                put(PL, f"{PC[y]}{r}", S[s][k][y], f)
            else:
                if k in ("rev", "net", "cs", "ats", "eps", "eps_adj"): put(PL, f"{PC[y]}{r}", H[k][y], f)
                elif k == "opm_adj": put(PL, f"{PC[y]}{r}", H["ebit_adj"][y] / H["rev"][y], f)
                elif k == "opm": put(PL, f"{PC[y]}{r}", H["ebit"][y] / H["rev"][y], f)
        r += 1
    r += 1
text(PL, SUM0 + 3 * SUMH, 1, "註：FY2025A 為實績（AI 與非 AI 公司未拆，故 AI 列空白）；FY2026E 三塊＝公司投資人日說的全年金額 × 縮放係數（使合計＝前三季實績＋第四季指引）；AI 占比是假設。FY2026E 的 EPS＝前三季實績＋第四季指引（GAAP 第四季＝調整後指引扣股票薪酬、攤銷與重組）。")
# 2026 錨點明細
r = DER0 + 3 * (len(DER) + 2)
text(PL, r, 1, "FY2026E 錨點（十億美元）", True); PL.cell(r, 1).fill = HDR; r += 1
for j, h in enumerate(["項目", "2025 實績", "2026 前三季實績", "公司說的 2026 全年", "2026E（縮放後）"], 1):
    text(PL, r, j, h, True)
r += 1
A26R = {}
for k, lb, ck in (("net", "Networking", "co_net26"), ("cs", "Compute & Storage", "co_cs26"), ("ats", "ATS", "co_ats26")):
    A26R[k] = r; text(PL, r, 1, lb)
    put(PL, f"B{r}", H[k][2025], N); put(PL, f"C{r}", H[k][2026], N); put(PL, f"D{r}", I[ck], N); put(PL, f"E{r}", O["m26"][k], N); r += 1
text(PL, r, 1, "縮放係數（前三季實績＋第四季指引 ÷ 公司說的三塊合計）"); put(PL, f"E{r}", O["k26"], "0.000000"); A26R["k26"] = r; r += 1
text(PL, r, 1, "FY2026E 營收（前三季實績＋第四季指引）"); put(PL, f"E{r}", O["rev26"], N); r += 1
text(PL, r, 1, "AI 交換器營收 2026E（Networking × ai_net26）"); put(PL, f"E{r}", O["nai26"], N); A26R["nai26"] = r; r += 1
text(PL, r, 1, "AI 運算平台營收 2026E（Compute & Storage × ai_cs26）"); put(PL, f"E{r}", O["cai26"], N); A26R["cai26"] = r; r += 1
text(PL, r, 1, "Celestica 占 AI 交換器市場（2026 校準）"); put(PL, f"E{r}", O["sh_sw"], P1); A26R["sh_sw"] = r; r += 1
text(PL, r, 1, "Celestica 占 ASIC 系統市場（2026 校準）"); put(PL, f"E{r}", O["sh_as"], P1); A26R["sh_as"] = r; r += 1
text(PL, r, 1, "調整後營業利益 2026E（前三季實績＋第四季營收 × 第四季利益率）"); put(PL, f"E{r}", O["eba26"], N); r += 2
text(PL, r, 1, "核對（應為 0）", True); r += 1
CK = r
text(PL, r, 1, "核對：2026E 三塊合計 − 2026E 營收（應為 0）"); put(PL, f"E{r}", SUM(*O["m26"].values()) - O["rev26"], "0.000"); r += 1
for s in SC:
    text(PL, r, 1, f"核對：情境 {s} 五塊合計 − 營收（應為 0）")
    for y in YF:
        R = S[s]; put(PL, f"{PC[y]}{r}", R["nai"][y] + R["noth"][y] + R["cai"][y] + R["stor"][y] + R["ats"][y] - R["rev"][y], "0.000")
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
# 2026E：前三季實績＋第四季（營收指引 × 調整後利益率 − 非核心項目〔股票薪酬率 × 營收＋攤銷與重組四分之一〕，淨財務成本與稅率同預估年度）
q4e = I["q4_rev"] * I["q4_opm"] - I["sbc_r"] * I["q4_rev"] - (I["amort"] + I["restr"]) * 0.25
q4ebt = q4e - I["nfin"] * 0.25
q4tax = q4ebt * I["tax_r"]
E26 = {"rev": O["rev26"], "ebit": H["ebit"][2026] + q4e, "ebt": H["ebt"][2026] + q4ebt, "tax": H["tax"][2026] + q4tax}
E26["ni"] = E26["ebt"] - E26["tax"]
GM = lambda y: B_["ebit_adj"][y] / B_["rev"][y]
OPX = lambda y: I["opx_r"] * B_["rev"][y] + I["sbc_r"] * B_["rev"][y] + I["amort"] + I["restr"]
E26["opx"] = H["sga"][2026] + H["rnd"][2026] + H["amort"][2026] + H["restr"][2026] + (H["sga"][2026] + H["rnd"][2026]) / H["rev"][2026] * I["q4_rev"] + I["sbc_r"] * I["q4_rev"] + (I["amort"] + I["restr"]) * 0.25
E26["cogs"] = E26["rev"] - E26["ebit"] - E26["opx"]
ISR = {}
for lb, unit, fa, fe, fmt in [
    ("營收", "十億美元", lambda y: H["rev"][y], lambda y: B_["rev"][y], N),
    ("營業成本", "十億美元", lambda y: H["cogs"][y], lambda y: B_["rev"][y] - B_["ebit"][y] - OPX(y), N),
    ("毛利", "十億美元", lambda y: H["rev"][y] - H["cogs"][y], lambda y: B_["ebit"][y] + OPX(y), N),
    ("毛利率", "%", lambda y: (H["rev"][y] - H["cogs"][y]) / H["rev"][y], lambda y: (B_["ebit"][y] + OPX(y)) / B_["rev"][y], P1),
    ("營業費用", "十億美元", lambda y: H["sga"][y] + H["rnd"][y] + H["amort"][y] + H["restr"][y], lambda y: OPX(y), N),
    ("營業利益", "十億美元", lambda y: H["ebit"][y], lambda y: B_["ebit"][y], N),
    ("營業利益率", "%", lambda y: H["ebit"][y] / H["rev"][y], lambda y: B_["opm"][y], P1),
    ("其他收入（財務成本與雜項淨額）", "十億美元", lambda y: H["ebt"][y] - H["ebit"][y], lambda y: B_["ebt"][y] - B_["ebit"][y], N),
    ("稅前利益", "十億美元", lambda y: H["ebt"][y], lambda y: B_["ebt"][y], N),
    ("所得稅", "十億美元", lambda y: H["tax"][y], lambda y: B_["tax"][y], N),
    ("歸屬母公司淨利", "十億美元", lambda y: H["ni"][y], lambda y: B_["ni"][y], N),
    ("稀釋股數", "十億股", lambda y: H["sh"][y], lambda y: B_["sh"][y], "0.0000"),
    ("EPS（稀釋）", "美元", lambda y: H["eps"][y], lambda y: B_["eps"][y], N)]:
    ISR[lb] = r; text(PL, r, 1, lb); text(PL, r, 2, unit)
    for i, y in enumerate(ISY):
        if y <= 2025: v = fa(y)
        elif y == 2026:
            v = {"營收": E26["rev"], "營業成本": E26["cogs"], "毛利": E26["rev"] - E26["cogs"], "毛利率": (E26["rev"] - E26["cogs"]) / E26["rev"], "營業費用": E26["opx"], "營業利益": E26["ebit"], "營業利益率": E26["ebit"] / E26["rev"], "其他收入（財務成本與雜項淨額）": E26["ebt"] - E26["ebit"], "稅前利益": E26["ebt"], "所得稅": E26["tax"],
                 "歸屬母公司淨利": E26["ni"], "稀釋股數": I["sh_v"], "EPS（稀釋）": E26["ni"] / I["sh_v"]}[lb]
        else: v = fe(y)
        put(PL, f"{COL(3 + i)}{r}", v, fmt)
    r += 1
text(PL, r, 1, "註：營業費用＝管銷＋研發＋攤銷＋重組；FY2026E 第四季的管銷與研發＝營收 × 2026 前三季比率；預估年度＝營收 × opx_r（只拆分成本與費用，營業利益由分部利益率推得），另加股票薪酬（sbc_r）、攤銷與重組。FY2026E 的 EPS 以評價用股數計（與分季加總略有差異）。"); r += 1
text(PL, r, 1, "核對：標準損益表 營收 − 營業成本 − 營業費用 − 營業利益（應為 0）")
for i, y in enumerate(ISY):
    if y >= 2027: put(PL, f"{COL(3 + i)}{r}", B_["rev"][y] - (B_["rev"][y] - B_["ebit"][y] - OPX(y)) - OPX(y) - B_["ebit"][y], "0.000")
r += 1
text(PL, r, 1, "核對：標準損益表 稅前 − 所得稅 − 淨利（應為 0）")
for i, y in enumerate(ISY):
    if y >= 2027: put(PL, f"{COL(3 + i)}{r}", B_["ebt"][y] - B_["tax"][y] - B_["ni"][y], "0.000")
r += 1
RM.update(PR=PR, SR=SR, ISR=ISR, ISH=ISH, CK=CK, PC=PC, A26R=A26R)

# ───────── DCF ─────────
DC = sheet("DCF")
text(DC, 1, 1, "DCF — 無槓桿自由現金流（FCFF）折現明細（三情境；十億美元）。評價日 2026-12-31；資產負債表日 2026-09-30；2026 第四季自由現金流另計入淨現金（stub）；各年期中折現。", True)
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
text(VA, 1, 1, "Val — 估值（美元）。目標價＝DCF（情境加權）× tp_w_dcf ＋ Comparable（相對倍數調整後）×（1 − tp_w_dcf）。評等依常設規則；收支關卡未過且評等為買進以上時改為「收支不足」。", True)
text(VA, 2, 1, "Comparable 用公司調整後 EPS（與同業共識前瞻 P/E 同口徑；排除股票薪酬、總報酬交換公允價值、攤銷與重組）；DCF 用 GAAP 營業利益（已扣股票薪酬）。")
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
vrow(7, "beta", "β＝(β_u＋beta_adj) ×（1＋（1 − tax_w）× D/E）", [V["beta"]], "0.000", f"自算產業 β：US 伺服器／EMS 無槓桿 β_u（Blume 調整後）依本公司市值 D/E {V['beta_de'].v:.4f} 重新加槓桿（Hamada；docs/plan/自算產業β_20261105.md）")
vrow(8, "ke", "股權成本 ke＝rf ＋ β × ERP", [V["ke"]], P2, "rf 為美國 10 年期公債殖利率")
vrow(9, "kdat", "稅後債務成本 kd ×（1 − t）", [V["kdat"]], P2)
vrow(10, "wE", "權益占資本 E ÷（E＋D）（市值；D＝債務＋租賃）", [V["wE"]], P2)
vrow(11, "wacc", "WACC", [V["wacc"]], P2, "(E × ke ＋ D × kd ×（1 − t）) ÷ (E ＋ D)＋wacc_adj")
vrow(12, "g", "永續成長率 g＝MIN(g_cap, rf)＋g_adj", [V["g"]], P2)
vrow(13, "ronic", "永續期 RONIC＝WACC＋ronic_sp", [V["ronic"]], P2, "終值再投資率＝g ÷ RONIC")
vrow(14, "pv", "明確期 FCFF 現值", D3("pv_sum"), N, "FY2027–FY2032；明細見 DCF 頁")
vrow(15, "pvtv", "終值現值", D3("pv_tv"), N)
vrow(16, "ev", "企業價值 EV", D3("ev"), N)
vrow(17, "nc", "＋淨現金（現金 − 債務 − 租賃）", [V["nc"], V["nc"], V["nc"]], N, "資產負債表日 2026-09-30（含 2026-08 增資淨額 33.9 億美元）")
vrow(18, "stub", "＋Stub 期自由現金流（2026 第四季）", [I["stub_fcf"]] * 3, N, "In 頁 stub_fcf（全年指引 − 前三季）")
vrow(19, "ncvd", "淨現金滾到評價日（＝淨現金＋stub 自由現金流；不配息）", D3("nc_vd"), N)
vrow(20, "sh", "評價用稀釋股數", [I["sh_v"]] * 3, "0.0000", "十億股")
vrow(21, "psvd", "DCF 情境每股價值（評價日）", D3("ps_vd"), N)
vrow(22, "ps12", "DCF 情境價值推到 12 個月後（×（1＋ke）^t_tgt；不配息）", D3("ps12"), N)
vrow(23, "tvsh", "  其中：終值現值占 EV", D3("tvsh"), P1)
vrow(24, "evebitda", "  隱含終值 EV／EBITDA", [V["S"][s]["tv"] / V["S"][s]["ebitda33"] for s in SC], "0.00", "終值 ÷ FY2033 EBITDA（GAAP 營業利益＋折舊攤銷，各 ×（1＋g））")
vrow(25, "dcf_tp", "DCF 目標價（情境加權）", [V["dcf_tp"]], N, "Σ 情境權重 × 情境價值（已推到 12 個月後）")
text(VA, 27, 1, "0.2 Comparable（市場主流同業前瞻 P/E；名單在看結果前定好：美股 EMS 兩家、台灣伺服器代工三家；v0.2 補智邦）", True)
for j, h in enumerate(["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源"], 1):
    text(VA, 28, j, h, True); VA.cell(28, j).fill = HDR
PEERS = [("pe_flex", "Flex（EMS；資料中心電源與機櫃）", "FLEX"), ("pe_jbl", "Jabil（EMS；AI 資料中心基礎設施）", "JBL"), ("pe_hh", "鴻海（AI 伺服器整櫃與網通代工）", "2317.TW"),
         ("pe_qci", "廣達（超大規模業者伺服器與 ASIC 機櫃）", "2382.TW"), ("pe_wiw", "緯穎（超大規模業者客製 ASIC 機櫃）", "6669.TW"), ("pe_acc", "智邦（超大規模業者白牌交換器）", "2345.TW")]
for i, (k, nm, tk) in enumerate(PEERS):
    rr_ = 29 + i; text(VA, rr_, 1, nm); text(VA, rr_, 2, tk); put(VA, f"C{rr_}", I[k], "0.00"); text(VA, rr_, 4, m.rows[IR[k] - 4]["date"]); text(VA, rr_, 5, m.rows[IR[k] - 4]["source"])
vrow(35, "peer_med", "同業前瞻 P/E 中位數", [V["peer_med"]], "0.00", "6 家中位數（v0.2 加入智邦：白牌交換器最直接的對手）；缺：Sanmina（SANM）收盤檔沒有")
vrow(36, "feps", "12 個月後的前瞻 EPS（情境加權；公司調整後）", [V["feps"]], N, f"目標時點＝股價日＋12 個月（{int(PXD[:4]) + 1}{PXD[4:]}）起算的 12 個月；由 In 頁 ntm_x 依天數在兩個曆年間加權（2028 年占 {(I['ntm_x'].v % 1) * 100:.0f}%）")
vrow(37, "comp", "Comparable 目標價（市場主流同業法）", [V["comp"]], N, "同業中位數 × 前瞻 EPS（未調整，不進加權）")
text(VA, 38, 1, "  各情境前瞻 EPS（A／B／C）"); [put(VA, f"{c}38", V["S"][s]["feps"], N) for c, s in zip("BCD", SC)]
text(VA, 40, 1, "0.5 相對倍數調整（Comparable 目標倍數＝同業中位數 × 本公司 10 年相對同業的前瞻 P/E 比；tools/relative_multiple.py 同法）", True)
for j, h in enumerate(["公司", "代號", "10 年中位數（2017–2026 年度窗口）", "納入"], 1):
    text(VA, 41, j, h, True); VA.cell(41, j).fill = HDR
for i, (k, nm, tk, inc) in enumerate([("h10_own", "Celestica（本公司）", "CLS", "本公司"), ("h10_flex", "Flex", "FLEX", "是"), ("h10_jbl", "Jabil", "JBL", "是"), ("h10_hh", "鴻海", "2317.TW", "是"), ("h10_qci", "廣達", "2382.TW", "是"), ("h10_wiw", "緯穎", "6669.TW", "是（9 年）"), ("h10_acc", "智邦", "2345.TW", "是")]):
    text(VA, 42 + i, 1, nm); text(VA, 42 + i, 2, tk); put(VA, f"C{42 + i}", I[k], "0.00"); text(VA, 42 + i, 4, inc)
vrow(49, "own10", "本公司 10 年中位數（納入值）", [I["h10_own"]], "0.00")
put(VA, "B50", w(float(len(PE)))); text(VA, 50, 1, "納入的同業家數"); VR["npeer"] = 50
vrow(51, "h10p", "同業 10 年中位數的中位數", [V["h10_peer"]], "0.00")
vrow(52, "rmraw", "原始比值（本公司 ÷ 同業）", [V["rm_raw"]], "0.000", "＜1＝本公司長期比同業便宜（折價）")
vrow(53, "rm", "相對倍數調整係數", [V["rm"]], "0.000", "夾在 rm_lo～rm_hi")
vrow(54, "comp_adj", "Comparable 目標價（相對倍數調整後）", [V["comp_adj"]], N, "＝Comparable 目標價 × 調整係數；加權目標價使用本列")
text(VA, 56, 1, "0.3 結論", True)
for j, h in enumerate(["項目", "數值", "", "", "說明"], 1):
    text(VA, 57, j, h, True); VA.cell(57, j).fill = HDR
vrow(58, "tp", "目標價（DCF 與 Comparable 加權）", [V["tp"]], N, "tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable（相對倍數調整後）")
vrow(59, "cons", "市場共識目標價", [I["cons_tp"]], N, "stockanalysis：23 位分析師平均 450.29（中位數 450，340–535），頁面日期 2026-12-10")
vrow(60, "up", "上檔空間：加權目標價", [V["up"]], P1, f"現價＝In 頁 px（{PXD} 收盤）")
vrow(61, "up_comp", "上檔空間：Comparable 目標價（未調整）", [V["up_comp"]], P1, "市場主流同業法；不進加權")
vrow(62, "gate", "收支關卡（FY2026–FY2030 FCFF − 稅後淨利息 − 股利，情境 B；十億美元）", [O["gateB"]], N, "2026 為前三季實績＋第四季指引差額；不配息；≥ 0 為通過")
vrow(63, "rate", "投資建議", [V["rate"]], None, "上檔 >50% 強力買進、>25% 買進、下檔 >25% 放空、>50% 強力放空，其餘中立；收支關卡未過且買進以上＝收支不足")
vrow(64, "px", f"現價（{PXD} 收盤）", [I["px"]], N)
vrow(65, "pe_own", "本公司前瞻 P/E（未來 12 個月共識 EPS）", [I["pe_own"]], "0.00")
vrow(66, "pe27", "現價 ÷ FY2027／FY2028 調整後 EPS（情境 B）", [I["px"] / S["B"]["eps_adj"][2027], I["px"] / S["B"]["eps_adj"][2028]], "0.00", "B 欄 FY2027、C 欄 FY2028")
vrow(67, "w_sum", "核對：情境權重合計 − 1（應為 0）", [I["tp_wA"] + I["tp_wB"] + I["tp_wC"] - 1], "0.000")
RM["VR"] = VR

# ───────── RevDCF ─────────
RVs = sheet("RevDCF")
text(RVs, 1, 1, "RevDCF — 反向 DCF（情境 B）：現價要成立，哪一項要變成多少（每次只改一項，程式二分法反解：評價日每股價值＝現價）。", True)
text(RVs, 2, 1, "反解值由 model_celestica.py 求出後寫入本頁（數值格）；核對列為代回模型重算的殘差。")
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
    ("ir", "現價隱含的營收倍數", REV["i_revk"], "0.000", "FY2027–FY2032 營收同乘一個倍數（分部利益率不變）"),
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
    ("FY2026 EPS vs 共識（調整後）", I["cons_eps26"], "stockanalysis 2026-12-10", "美元", S["B"]["eps_adj"][2026]),
    ("FY2027 營收 vs 公司指引", I["co_rev27"], "2026 Q3 新聞稿", "十億美元", S["B"]["rev"][2027]),
    ("FY2027 EPS vs 公司指引（調整後）", I["co_eps27"], "2026 Q3 新聞稿", "美元", S["B"]["eps_adj"][2027]),
    ("FY2027 EPS vs 共識（調整後）", I["cons_eps27"], "TIKR 2026-11-03", "美元", S["B"]["eps_adj"][2027]),
    ("FY2027 調整後營業利益率 vs 公司指引", I["co_opm27"], "2026 Q3 新聞稿", "%", S["B"]["opm_adj"][2027])], 4):
    RCR[lb] = i; text(RC, i, 1, lb); put(RC, f"B{i}", ref, P1 if u == "%" else N); text(RC, i, 3, src); text(RC, i, 4, u); put(RC, f"E{i}", mv, P1 if u == "%" else N); put(RC, f"F{i}", mv / ref - 1, P1)
r = 12
text(RC, r, 1, "AI 量級（情境 B）", True); r += 1
for y in (2027, 2028, 2029):
    text(RC, r, 1, f"FY{y} AI 營收 ÷ AI IT 資本支出（日曆年）"); put(RC, f"B{r}", S["B"]["ai"][y] / O["cyS"]["B"][y], "0.000%"); put(RC, f"E{r}", O["cyS"]["B"][y], N); text(RC, r, 3, "E 欄＝AI IT 資本支出（十億美元，Siliconomics）"); r += 1
text(RC, r, 1, "FY2026 AI 營收 ÷ AI IT 資本支出（校準年）"); put(RC, f"B{r}", S["B"]["ai"][2026] / O["cyS"]["B"][2026], "0.000%"); r += 1
text(RC, r, 1, "ASIC 系統市場 FY2028 ÷ FY2027（情境 B；Siliconomics 基準）"); put(RC, f"B{r}", O["asmS"]["B"][2028] / O["asmS"]["B"][2027], "0.000"); RCR["asm28"] = r; r += 1
text(RC, r, 1, "AI 交換器市場 FY2028 ÷ FY2027（Siliconomics × 網通模型強度）"); put(RC, f"B{r}", O["swmS"]["B"][2028] / O["swmS"]["B"][2027], "0.000"); RCR["swm28"] = r; r += 1
text(RC, r, 1, "FY2028 營收 ÷ FY2027（情境 A／B／C；公司說 2028 年客戶需求預測「明顯高於」2027 年指引）")
for c, s in zip("BCD", SC):
    put(RC, f"{c}{r}", S[s]["rev"][2028] / S[s]["rev"][2027], "0.000")
RCR["rev28"] = r; r += 1
RM["RCR"] = RCR

# ───────── Sens ─────────
SE = sheet("Sens")
text(SE, 1, 1, f"Sens — 敏感度（整本重算 {SJ['n']} 案；每案改所列輸入後由程式從頭重算三情境、DCF、Comparable 與評等）。基準加權目標價 {V['tp'].v:,.2f} 美元；FY2028 EPS 為情境 B 的調整後 EPS。快照 celestica/data/sens_v01.json。", True)
text(SE, 2, 1, f"改變評等的案數：{SJ['n_flip']}（見 G 欄）。幅度（×0.85、−1pt 等）是測試設定；單一輸入的低／高讀 In 頁 D、F 欄。")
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

# ───────── Coord（三層協調 C4 兩讀數：tools/coord/coord.py add_sheet，於公式寫入後建立；本段只準備說明文字）─────────
_cs = lambda pre: [o for o in SJ["cases"] if o["group"].startswith(pre)][0]
_alt = _cs("產業部署 GW 改用另一側讀數（情境 B、C"); _alt3 = _cs("三個情境（含樂觀）的產業量都乘另一側讀數"); _uc = _cs("2028、2029 年產業量三個情境都不打折")
CO_TXT = [
    ("Coord（續）— 讀取的上游層級（AI 算力：Siliconomics v0.24 快照、markets/network v0.2.3 成品；只讀）", True),
    ("讀取項目：SIF_AIITCapex_Base（CY2026–CY2029 AI IT 資本支出）→ aic_*；SIF_UnitsPlat_tpu、SIF_UnitsPlat_oth（TPU 與其他 ASIC 顆數）、SIF_UnitsCoef_Base（基準顆數係數）、SIF_it_TPU、SIF_it_ASIC（每顆 IT 資本支出）→ u_*、ucoef_*、it_*；網通模型 Mkt 頁「交換晶片與交換器」÷「AI IT 資本支出」→ swint_*。建置時逐值核對。", False),
    (f"用途：AI 交換器營收＝AI IT 資本支出 × 交換器強度 × Celestica 份額；AI 運算平台營收＝ASIC 系統市場 × Celestica 份額。份額以 2026 年校準，之後的份額倍數是本模型假設（Assumed），不是上游的值。三個情境的 2028、2029 年產業量各乘自己的顆數係數（樂觀＝原始顆數、基準＝Siliconomics 基準、保守 {I['um28_C'].v:.3f}、{I['um29_C'].v:.3f}；um28_*／um29_*，與台積電、智邦、Arista 同一組）；AI IT 資本支出的上游基準已含基準係數，所以情境量＝基準量 × um ÷ ucoef。網通模型的 AI IT 資本支出 CY2028–CY2029 高於 Siliconomics v0.24，所以只讀它的強度（比例），不讀金額。", False),
    (f"兩讀數的算法（tools/coord/README.md 固定規格）：另一側讀數＝情境 B、C 的 AI IT 資本支出與 ASIC 系統市場 CY2027 起 × wta_27／28／29（＝SIF_DeployGW_AltRatio，CY2030 起沿 wta_29），情境 A 不縮放；2026 年校準份額不重算。"
     f"Sens 頁同算法一案 {_alt['tp']:,.2f}（{_alt['rate']}），與上表另一側讀數相同。若情境 A 也縮放為 {_alt3['tp']:,.2f}（{pc(_alt3['tp'] / I['px'].v - 1)}，{_alt3['rate']}），只供對照、不進兩讀數表。"
     f"三個情境的 2028、2029 年產業量都不打折（顆數係數＝1；基準 {I['ucoef_2028'].v:.3f}、{I['ucoef_2029'].v:.3f}）：{_uc['tp']:,.2f}（{pc(_uc['rel'])}），{_uc['rate']}。", False),
    ("ATS（航太國防、工業、醫療、資本設備）與 Networking 非 AI、儲存用公司揭露與成長假設，未讀實體 AI 地圖或其他層級。", False)]

# ───────── Sources ─────────
SO = sheet("Sources")
text(SO, 1, 1, "來源（公司申報＝Verified；公司說法、券商、資料商、媒體＝Interested-party）", True)
for i, (a_, b_) in enumerate([
    ("Celestica FY2025 10-K（2026-02-27）", "https://www.sec.gov/Archives/edgar/data/1030894/000103089426000011/cls-20251231.htm"),
    ("Celestica 2026 第三季 10-Q（2026-10-26）", "https://www.sec.gov/Archives/edgar/data/1030894/000103089426000050/cls-20260930.htm"),
    ("Celestica 2026 第三季財報新聞稿（8-K Ex-99.1，2026-10-26）", "https://www.sec.gov/Archives/edgar/data/1030894/000103089426000049/cls-20260930prcondensedfs.htm"),
    ("Celestica 2025 第四季財報新聞稿（8-K Ex-99.1，2026-01-28）", "https://www.sec.gov/Archives/edgar/data/1030894/000103089426000006/cls-20251231prcondensedfs.htm"),
    ("SEC XBRL companyfacts（CIK 1030894）", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001030894.json"),
    ("2026 第三季法說暨投資人日逐字稿（roic.ai）", "https://www.roic.ai/quote/CLS/transcripts/2026-year/3-quarter"),
    ("stockanalysis：CLS 預測與統計頁", "https://stockanalysis.com/stocks/cls/forecast/ ；https://stockanalysis.com/stocks/cls/statistics/"),
    ("同業未來 12 個月共識（FLEX、JBL、2317、2382、6669、2345）", "https://stockanalysis.com/stocks/<代號>/forecast/ ；https://stockanalysis.com/quote/tpe/<代號>/forecast/；逐家出處與日期見 In 頁 pe_*"),
    ("TIKR：2027 年共識 EPS 22.24（2026-11-03）", "https://www.tikr.com/blog/celestica-lost-36-in-a-month-cibc-sees-101-upside-from-here"),
    ("Siliconomics v0.24 快照", "siliconomics/data/siliconomics_snapshot_v0.24.json"),
    ("AI 網通市場模型 v0.2.3", "markets/network/dist/20261026_AI網通市場模型_v0.2.3.xlsx"),
    ("十年前瞻 P/E", "tools/data/fwd_mult_hist.csv（Bloomberg BEST_PE_RATIO）"),
    ("收盤價", "markets/invest_map/data/closes_extra_20261221_b2.csv；markets/prices/closes_frozen_20261219.csv（廣達、緯穎）"),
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
wb.defined_names["tp_comp_adj"] = DefinedName("tp_comp_adj", attr_text=f"Val!$B${VR['comp_adj']}")   # 相對倍數調整後 Comparable（進加權）；Coord 兩讀數表並列用
_CR = COORD.add_sheet(wb, HERE, SIL)   # 三層協調 C4：Coord 頁兩讀數目標價（快照 celestica/coord_alt.json；alt_run.py 建置中不建）；版本維持 v0.1，不呼叫 COORD.stamp
if _CR is None:
    CO = wb.create_sheet("Coord"); r0 = 1
else:
    CO = wb["Coord"]; r0 = CO.max_row + 2
    assert abs(json.load(open(os.path.join(HERE, "coord_alt.json"), encoding="utf-8"))["alt"]["tp"] - _alt["tp"]) < 1e-6, "Sens 另一側讀數一案與 coord_alt.json 不一致：先重跑 alt_run"
wb.move_sheet("Coord", offset=wb.sheetnames.index("Sources") - wb.sheetnames.index("Coord"))
CO_ROWS = []
for k_, (t_, b_) in enumerate(CO_TXT):
    text(CO, r0 + k_, 1, t_, b_); CO_ROWS.append(r0 + k_)
RM["CO_ROWS"] = CO_ROWS; RM["COORD"] = _CR
EXP = {f"{ws.title}!{addr}": x.v for ws, addr, x, fmt, first in REC}
if A.expected: json.dump(EXP, open(A.expected, "w", encoding="utf-8"), ensure_ascii=False)
RM["VER"] = VER
if A.rowmap: json.dump(RM, open(A.rowmap, "w", encoding="utf-8"), ensure_ascii=False)

# ───────── README（文字；數字取自程式值）─────────
SBv, SA, SCc = S["B"], S["A"], S["C"]
top3 = sorted([g for g in groups.items() if all(x["kind"] != "估值" for x in g[1].values())], key=lambda kv: -max(abs(x["rel"]) for x in kv[1].values()))[:3]
own = _cs("同業比較法：改用本公司現價前瞻"); flat = _cs("2028 年起份額不再增加")
README = [
    f"Celestica（CLS）個股模型 {VER}（{VDATE}；現價 {PXD} 收盤 {I['px'].v:.2f} 美元）— 加權目標價 {f2(V['tp'].v)} 美元、上檔 {pc(V['up'].v)}，{V['rate'].v}。DCF {f2(V['dcf_tp'].v)}、Comparable（相對倍數調整後）{f2(V['comp_adj'].v)}。讀 Siliconomics v0.24（AI IT 資本支出、TPU 與其他 ASIC 顆數、基準顆數係數）與 AI 網通模型 v0.2.3（交換器強度）。",
    "命題與核心問題",
    f"(1) 對上投資主軸：算力硬體多屬「靠出貨量」的段落，12-15 方向表為偏空；代工毛利薄（2026E 調整後營業利益率 {SBv['opm_adj'][2026].v * 100:.1f}%）、客戶集中（2026 前三季前三大客戶占 34%、16%、15%）。Celestica 的差異在設計參與（HPS，客戶出規格、Celestica 做設計與製造）：超大規模業者的白牌交換器（800G 以上出貨第一）與客製 ASIC 運算平台（Google TPU 等）[Interested-party：公司法說]。2026E AI 營收約 {f2(SBv['ai'][2026].v)} 十億美元、占營收 {SBv['ai_sh'][2026].v * 100:.0f}%（Assumed 拆分）。核心問題：超大規模業者自研 ASIC 與白牌交換器的出貨量、Celestica 的份額能否持續，以及利益率能否守住；Siliconomics 與網通模型的量是否支持現價。",
    f"(2) 市場怎麼定價、模型認為的營運現實差在哪：現價是未來 12 個月共識 EPS 的 {I['pe_own'].v:.1f} 倍，與 6 家同業中位數 {V['peer_med'].v:.1f} 倍相近；Celestica 十年來倍數是同業的 {V['rm_raw'].v:.2f} 倍。模型基準接受公司 2027 年指引（營收 {f2(SBv['rev'][2027].v)}、調整後 EPS {SBv['eps_adj'][2027].v:.2f}；指引 40.0、21.50），差在 2028 年以後：Siliconomics 基準的 ASIC 系統市場 2028 年比 2027 年少 {(1 - O['asm'][2028].v / O['asm'][2027].v) * 100:.0f}%（基準顆數係數 {I['ucoef_2028'].v:.3f}），AI 交換器市場只增 {(O['swm'][2028].v / O['swm'][2027].v - 1) * 100:.0f}%；即使份額在 2028 年再升（[Assumed]），基準營收 FY2028 {f2(SBv['rev'][2028].v)}、FY2029 {f2(SBv['rev'][2029].v)}，與公司說的「2028 年客戶需求預測明顯高於 2027 年」[Interested-party] 不同。最主要證據可驗證：2027 年指引、各案（OpenAI 推論系統、AMD Helios 交換器、1.6T 十案）與 Siliconomics 的量；承重而沒有實證的是 2028 年以後的份額路徑與 AI 占比 [Assumed]。",
    f"(3) 上檔空間：DCF {f2(V['dcf_tp'].v)}、同業法（相對倍數調整後）{f2(V['comp_adj'].v)}，各半得 {f2(V['tp'].v)}（{pc(V['up'].v)}），{V['rate'].v}。"
    f"Siliconomics 把 2027–2029 年標為對帳中，並列兩讀數：另一側讀數（情境 B、C 的產業量 × Wattonomics 換算比值）{f2(_alt['tp'])}（{pc(_alt['tp'] / I['px'].v - 1)}，{_alt['rate']}）；情境 A 也縮放時 {f2(_alt3['tp'])}（{pc(_alt3['tp'] / I['px'].v - 1)}，{_alt3['rate']}，只供對照）。"
    f"分析師平均目標價 {f2(I['cons_tp'].v)} 約是 2027 年共識 EPS 的 {I['cons_tp'].v / I['cons_eps27'].v:.1f} 倍；模型低約一半，主因是估值水準：同業法用 6 家同業中位數 {V['peer_med'].v:.2f} 倍 × 相對倍數調整 {V['rm'].v:.3f}（約 {V['peer_med'].v * V['rm'].v:.1f} 倍）× 股價日＋12 個月起算的 12 個月 EPS，DCF 用 WACC {V['wacc'].v * 100:.2f}%。"
    f"三個情境的 2028–2029 年產業量都不打折時是 {f2(_uc['tp'])}（{pc(_uc['tp'] / I['px'].v - 1)}，{_uc['rate']}）；同業法改用本公司現價倍數為 {f2(own['tp'])}（{pc(own['tp'] / I['px'].v - 1)}，{own['rate']}）。",
    "重點觀察",
    f"1. 2026E 營收 {f2(O['rev26'].v)}（年增 {(O['rev26'].v / H['rev'][2025].v - 1) * 100:.0f}%）：Networking {f2(O['m26']['net'].v)}、Compute & Storage {f2(O['m26']['cs'].v)}、ATS {f2(O['m26']['ats'].v)}；2027 年指引 40.0（CCS 年增約 110%）。",
    f"2. AI 營收基準 FY2027 {f2(SBv['ai'][2027].v)}、FY2028 {f2(SBv['ai'][2028].v)}、FY2029 {f2(SBv['ai'][2029].v)}；樂觀 FY2029 {f2(SA['ai'][2029].v)}、保守 {f2(SCc['ai'][2029].v)}。2026 校準：交換器份額 {O['sh_sw'].v * 100:.1f}%、ASIC 系統份額 {O['sh_as'].v * 100:.1f}%（Assumed）。",
    f"3. 調整後 EPS 基準 FY2027 {SBv['eps_adj'][2027].v:.2f}、FY2028 {SBv['eps_adj'][2028].v:.2f}、FY2029 {SBv['eps_adj'][2029].v:.2f}；共識 FY2027 {I['cons_eps27'].v:.2f}。2028 年起份額不再增加的案例為 {f2(flat['tp'])}（{pc(flat['rel'])}）。",
    f"4. 收支關卡（FY2026–FY2030，情境 B）：{f2(O['gateB'].v)} 十億美元，通過（評等為{V['rate'].v}，關卡不影響評等）；2027 年營運資金投資使 FCFF 約 {f2(SBv['fcff'][2027].v)}。",
    f"5. 敏感度 {SJ['n']} 案中 {SJ['n_flip']} 案改變評等；營運面最大三項：{'、'.join(g for g, _ in top3)}。",
    "決策紀錄",
    "D1（2026-12-21）：同業名單在看結果前依業務重疊定為 5 家（Flex、Jabil、鴻海、廣達、緯穎）；收盤檔沒有 Sanmina、智邦。本公司與 5 家同業都在 tools/data/fwd_mult_hist.csv，做相對倍數調整。",
    "D2（2026-12-21）：營收拆成 AI 交換器、Networking 其他、AI 客製 ASIC 運算平台、儲存、ATS 五塊；AI 兩塊讀 Siliconomics（量）× 份額，份額以 2026 年校準。",
    "D3（2026-12-21）：基準接受公司 2027 年指引（份額倍數使營收約 400 億美元，Assumed）；2028 年以後的量照 Siliconomics 基準（含顆數係數），不採用公司「2028 年明顯更高」的說法作為量；v0.2 起樂觀情境反映這個說法。",
    "D4（2026-12-21）：β 用自算產業 β「US 伺服器／EMS」（含本公司，Analogy）；調整後利益＝兩分部利益（公司口徑），GAAP 另扣股票薪酬、攤銷、重組。細節見 celestica/README.md。",
    f"D5（2026-12-21，獨立核對後修正）：Siliconomics 把 2027–2029 年標為對帳中，依三層協調規則 C4 並列兩讀數（Coord 頁；tools/coord 固定規格：情境 B、C 的產業量 × 另一側讀數比值、情境 A 不縮放、2026 年校準份額不重算），另一側讀數 {f2(_alt['tp'])}（{_alt['rate']}）；刪除原「AI 營收 × 讀數比 ÷ 2026 讀數比」重新校準的敏感度一案（189.85）；營運資金比率 nwc_r 改標 Assumed（區間 0.04–0.12）。",
    f"D6（2026-12-25，v0.2）：(1) 樂觀情境的 2028、2029 年 AI 市場改用原始顆數、保守用上游的保守係數（{I['um28_C'].v:.3f}、{I['um29_C'].v:.3f}；前版三情境共用基準係數，樂觀情境也先打折）；ASIC 系統市場與 AI 交換器市場同一口徑，因為上游 AI IT 資本支出已含同一個係數。(2) 同業補智邦（6 家），相對倍數同步重算；Jabil 改用 12 月財報後全年指引。(3) 獨立挑戰後：同業本益比的每股盈餘改用全庫共用同業表的未來 12 個月共識；同業法的每股盈餘改為股價日＋12 個月起算、依天數加權；敏感度加列非 NVIDIA 平台係數讀法、樂觀情境只留產業量不打折、情境權重 30／50／20。只換回 v0.1 的共用係數是 {f2(_cs('2028、2029 年產業量三個情境都用基準係數')['tp'])}；只用 Flex、Jabil 兩家同業是 {f2(_cs('同業比較法：只用美股 EMS')['tp'])}（{_cs('同業比較法：只用美股 EMS')['rate']}；買進線 {f2(I['px'].v * 1.25)}）；ASIC 系統市場改用非 NVIDIA 平台係數是 {f2(_cs('ASIC 系統市場改用非 NVIDIA')['tp'])}（{_cs('ASIC 系統市場改用非 NVIDIA')['rate']}）；樂觀情境的份額與利益率改用基準值是 {f2(_cs('樂觀情境的份額與利益率')['tp'])}。",
    "整合待辦（由主持者整合；本版沒有改共用檔）：見 celestica/README.md 最後一節。",
]
for i, t in enumerate(README, 1):
    RD.cell(i, 1, _v(t))
RD["A1"].font = BOLD
RD.column_dimensions["A"].width = 160
wb.save(A.out)
print("寫出", A.out, "公式／數值格", len(REC))
