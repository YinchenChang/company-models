# 市場 GW 敏感度：一次只改一個假設，重建、重算後讀年新增、年底（毛額、淨額）與不含中國的 GW。
# 用法：python3 wattonomics/tools/gw_sensitivity.py <版本，例 v0.5.0> [<輸出 csv>]
# 只在暫存目錄產生變體，不改輸入表與現行活頁簿；四個變體同時算，全部約半分鐘。
import csv, os, re, shutil, subprocess, sys, tempfile
from concurrent.futures import ThreadPoolExecutor
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
BUILD = os.path.join(ROOT, "wattonomics", "builder", "build.py")
INCSV = os.path.join(ROOT, "wattonomics", "data", "inputs", "in.csv")
YEARS = range(2025, 2033)
OUT = ["WIF_MktGW_Add", "WIF_MktGW_AddExCN", "WIF_MktGW_YE", "WIF_MktGW_YENet", "WIF_Spend_total"]   # 前四個 GW、最後一個十億美元
POL = ("pol_h_2029", "pol_h_2030", "pol_c_2029", "pol_c_2030")
CAP4 = [f"g{it}_{p}" for it in ("cap", "capai", "nai") for p in ("msft", "googl", "amzn", "meta")]   # N–Q 欄＝FY2029–FY2032
# (代號, 說明, {輸入鍵: 改用哪一欄或數值}, Tokenomics 每 GW 成本欄（或 Rubin Ultra 每 IT GW 的 IT 資本支出數值，十億美元）, WO_OFF)
VARIANTS = [
    ("base", "基準", {}, None, ""),
    ("pol_off", "政治與融資折減全部不扣", {"pol_on": 0}, None, ""),
    ("pol_old", "四大雲端 2030 年也扣 5%", {"pol_h_2030": 0.05}, None, ""),
    ("pol_hi", "折減比例全取高值", {k: "J" for k in POL}, None, ""),
    ("cost_lo", "每 GW 建置成本取 Tokenomics 低值", {}, "D", ""),
    ("cost_hi", "每 GW 建置成本取 Tokenomics 高值", {}, "F", ""),
    ("hyp29_up", "四大雲端 2029 年起資本支出比各公司模型高 10%", {k: ("NOPQ", 1.10) for k in CAP4}, None, ""),
    ("hyp29_dn", "四大雲端 2029 年起資本支出比各公司模型低 10%", {k: ("NOPQ", 0.90) for k in CAP4}, None, ""),
    ("up_nopol", "四大雲端 2029 年起資本支出高 10%，且折減全部不扣", {**{k: ("NOPQ", 1.10) for k in CAP4}, "pol_on": 0}, None, ""),
    ("capg0", "資本支出外推年增改 0%", {"cap_g_ext": 0}, None, ""),
    ("ownmw_off", "Oracle、CoreWeave 改回由資本支出推得", {}, None, "OWNMW"),
    ("atpu_off", "不另加 Anthropic 直接採購的 TPU（低值）", {"atpu_mode": "H"}, None, ""),
    ("atpu_hi", "Anthropic 直接採購的 TPU 取高值", {"atpu_mode": "J"}, None, ""),
    ("life_lo", "設備壽命取低值（影響淨額）", {"life_ret": "H"}, None, ""),
    ("life_hi", "設備壽命取高值（影響淨額）", {"life_ret": "J"}, None, ""),
    ("lag_lo", "付款到上線延遲取低值", {"lag_on": "H"}, None, ""),
    ("lag_hi", "付款到上線延遲取高值", {"lag_on": "J"}, None, ""),
    # Rubin Ultra 據報改兩顆運算晶粒（NVIDIA 未證實）：基準 37.59＝與 VR200 相同，區間 33–47（Assumed；Tokenomics 查證試算）
    ("ru2", "Rubin Ultra 改兩晶粒：每 GW 的 IT 成本 50.09 → 37.59（十億美元）", {}, 37.59, ""),
    ("ru2_lo", "Rubin Ultra 改兩晶粒，成本取低值 33", {}, 33.0, ""),
    ("ru2_hi", "Rubin Ultra 改兩晶粒，成本取高值 47", {}, 47.0, ""),
]


def sil_snapshot():
    """變體必須與現行活頁簿讀同一版 Siliconomics 快照（單層改值時會固定在舊版）：由活頁簿 SIL_In!A1 取版本。"""
    base = os.path.join(ROOT, "wattonomics", "model", open(os.path.join(ROOT, "wattonomics", "model", "CURRENT")).read().strip())
    m = re.search(r"Siliconomics_(v[0-9.]+[0-9])\.xlsx", str(openpyxl.load_workbook(base, read_only=True)["SIL_In"]["A1"].value))
    if not m: sys.exit("停止：SIL_In!A1 找不到 Siliconomics 版本")
    return f"siliconomics_snapshot_{m.group(1)}.json"


def run(v, ver, tmp):
    key, lab, ch, cost, off = v
    rows = list(csv.reader(open(INCSV, encoding="utf-8", newline="")))
    H = rows[0]; seen = set()
    for r in rows[1:]:
        if r[0] in ch:
            x = ch[r[0]]; seen.add(r[0])
            if isinstance(x, tuple):
                for c in x[0]:
                    i = H.index("col_" + c)
                    if r[i] != "": r[i] = repr(float(r[i]) * x[1])
                continue
            r[H.index("col_I")] = r[H.index("col_" + x)] if isinstance(x, str) else repr(x)
    if seen != set(ch):
        sys.exit(f"停止：{key} 找不到輸入鍵 {set(ch) - seen}")
    d = os.path.join(tmp, key); os.makedirs(os.path.join(d, "rc"))
    ic, raw = os.path.join(d, "in.csv"), os.path.join(d, "v.xlsx")
    with open(ic, "w", encoding="utf-8", newline="") as f:
        csv.writer(f, lineterminator="\n").writerows(rows)
    env = dict(os.environ, WO_OFF=off)
    base = os.path.join(ROOT, "wattonomics", "model", open(os.path.join(ROOT, "wattonomics", "model", "CURRENT")).read().strip())
    subprocess.run([sys.executable, BUILD, "--base", base, "--version", ver, "--inputs", ic, "--out", raw, "--sil-snapshot", sil_snapshot()], check=True, capture_output=True, env=env, cwd=ROOT)
    if isinstance(cost, float):
        wb = openpyxl.load_workbook(raw); ws = wb["TK_In"]
        at = {str(ws.cell(r, 3).value): r for r in range(5, ws.max_row + 1)}
        ws[f"E{at['TK_CapexTotal_RU']}"] = cost + ws[f"E{at['TK_CapexFacility_RU']}"].value
        ws[f"E{at['TK_CapexIT_RU']}"] = cost
        wb.save(raw)
    elif cost:
        wb = openpyxl.load_workbook(raw); ws = wb["TK_In"]; n = 0
        for r in range(5, ws.max_row + 1):
            if str(ws.cell(r, 1).value) in ("IF_CapexIT", "IF_CapexFacility", "IF_CapexTotal"):
                ws[f"E{r}"] = ws[f"{cost}{r}"].value; n += 1
        if n != 15:
            sys.exit(f"停止：TK_In 每 GW 成本列數 {n}，應為 15")
        wb.save(raw)
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", os.path.join(d, "rc"), raw], check=True, capture_output=True, cwd=ROOT)
    wb = openpyxl.load_workbook(os.path.join(d, "rc", "v.xlsx"), data_only=True)

    def val(nm):
        sh, ref = wb.defined_names[nm].attr_text.split("!")
        return wb[sh.strip("'")][ref.replace("$", "")].value
    return [[key, lab, o] + [round(val(f"{o}_{y}"), 6) for y in YEARS] for o in OUT]


def main():
    ver = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 else os.path.join(ROOT, "wattonomics", "data", f"gw_sensitivity_{ver}.csv")
    tmp = tempfile.mkdtemp(prefix="gwsens_")
    try:
        with ThreadPoolExecutor(4) as ex:
            res = list(ex.map(lambda v: run(v, ver, tmp), VARIANTS))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    with open(out, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f, lineterminator="\n"); w.writerow(["case", "label_zh", "name"] + [str(y) for y in YEARS])
        for r in res: w.writerows(r)
    print(f"寫出 {out}：{len(VARIANTS)} 個變體")


if __name__ == "__main__":
    main()
