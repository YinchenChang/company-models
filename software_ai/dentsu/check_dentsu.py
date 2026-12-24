#!/usr/bin/env python3
"""電通集團個股模型 v0.2 專屬核對：
1. 無錯誤值（#… 或 Err:）。
2. 成品值＝程式值：(a) tools/textdb/engine.py 照活頁簿公式文字由 repo 程式整本重算，逐格對照 LibreOffice 存下的值（相對誤差 ≤ 1e-9）；
   (b) 本檔以 data/inputs/in.csv 與成品 In 頁基準欄，獨立重算關鍵數字（股權成本、WACC、評價股數、淨現金、同業中位 P/S、Comparable 每股、
       情境 B FY2026 核心淨營收、加權目標價、上檔空間、評等），與成品比對。
3. 恆等式：Q 頁核對列、Seg 頁三情境 chk1、PL 頁對帳列、DCF 頁 FCFF 加總與收支關卡逐年加總、終值自洽、情境權重合計 1、落差分解合計。
4. 三情境分化：EV 排序 A ≥ B ≥ C。
5. README 記 Tokenomics 快照版本與合理性關卡。
6. 公開 repo：成品、README.md、閱讀頁不含非公開情境字樣（清單由環境變數 BANNED_WORDS_FILE 指定，一行一詞；清單本身不進 repo）。
用法：python3 check_dentsu.py <成品.xlsx> [<rowmap.json> [其他要掃描的文字檔 ...]]（省略 rowmap 時由 build_dentsu.py 重產）
"""
import csv, json, os, statistics, subprocess, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
x = sys.argv[1]
if len(sys.argv) >= 3:
    rm = json.load(open(sys.argv[2], encoding="utf-8"))
    extra = sys.argv[3:]
else:  # CI 只給成品：由建置程式重產列位置對照（不改成品）
    import tempfile
    _d = tempfile.mkdtemp()
    subprocess.run([sys.executable, os.path.join(HERE, "build_dentsu.py"), os.path.join(_d, "raw.xlsx"), "--rowmap", os.path.join(_d, "rowmap.json")],
                   check=True, capture_output=True)
    rm = json.load(open(os.path.join(_d, "rowmap.json"), encoding="utf-8"))
    extra = []
wb = openpyxl.load_workbook(x, data_only=True)
fail = []

for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:")):
                fail.append(f"{ws.title}!{c.coordinate} {c.value}")

eng = subprocess.run([sys.executable, os.path.join(ROOT, "tools", "textdb", "engine.py"), x, "--show", "5"], capture_output=True, text=True)
print("engine.py：" + (eng.stdout.strip().splitlines()[-1] if eng.stdout.strip() else eng.stderr.strip()[-200:]))
if eng.returncode != 0:
    fail.append("engine.py 重算與成品值不一致或有不支援寫法：" + eng.stdout.strip()[-300:])

In, V, PL, Seg, D, Q = wb["In"], wb["Val"], wb["PL"], wb["Seg"], wb["DCF"], wb["Q"]
IR, VR, PR, SR, DR = rm["IR"], rm["VR"], rm["PR"], rm["SR"], rm["DR"]
E = {k: In.cell(r, 5).value for k, r in IR.items()}
n_cmp = 0
for row in csv.DictReader(open(os.path.join(HERE, "data", "inputs", "in.csv"), encoding="utf-8")):
    try:
        v = float(row["value"])
    except ValueError:
        continue
    k = row["name"]
    if k in E and isinstance(E[k], (int, float)):
        n_cmp += 1
        if abs(E[k] - v) > 1e-9 * max(1, abs(v)):
            fail.append(f"In 頁 {k}＝{E[k]} 與 in.csv {v} 不同")
print(f"in.csv 數值列對成品 In 頁：比對 {n_cmp} 列")


def near(a, b, tol, what):
    if a is None or b is None or abs(a - b) > tol * max(1.0, abs(b)):
        fail.append(f"{what}：成品 {a} 對程式 {b}")


vv = lambda k, col=2: V.cell(VR[k], col).value
sh = E["sh_basic"] + E["sh_dil"]
near(vv("sh"), sh, 1e-9, "評價股數")
emkt = E["px"] * sh
b_un = statistics.median(E["b_" + k] / (1 + (1 - E["tx_peer"]) * E["de_" + k]) for k in ("omc", "pub", "wpp", "hav"))
beta = {1: (0.67 * b_un + 0.33 + E["beta_adj"]) * (1 + (1 - E["tax"]) * E["debt"] / emkt), 0: 0.67 * E["beta_raw"] + 0.33, 2: 0.67 * E["beta_peer"] + 0.33}[int(E["beta_src"])]
near(vv("beta_l"), beta, 1e-9, "採用 β")
ke = E["rf"] + beta * E["erp"]
near(vv("ke"), ke, 1e-9, "股權成本 ke")
ewt = emkt / (emkt + E["debt"])
wacc = ewt * ke + (1 - ewt) * (E["rf"] + E["kd_sp"]) * (1 - E["tax"]) + E["wacc_adj"]
near(vv("wacc"), wacc, 1e-9, "WACC")
netcash = E["cash"] - E["debt"] + E["assoc_bs"] + E["inv_eq"] - E["pens"] - E["putl"]   # 9-30 資產負債表；權益投資加回、類債扣除；非控制權益另按比例扣
near(vv("netcash"), netcash, 1e-9, "淨現金加權益法投資")
nr_ = E["nci_pct"]
near(vv("nci_r"), nr_, 1e-9, "非控制權益比例")
peers = [V.cell(VR[f"ps{i}"], 2).value for i in range(1, 5)]
psm = statistics.median(peers) if not E["ps_use_db"] else E["ps_med_db"]
near(vv("ps_med"), psm, 1e-9, "同業中位 P/S")
core26 = sum(E["m9_" + k] + (E["f25_" + k] - E["m9_" + k] / (1 + E["y9_" + k])) * (1 + E["g4_" + k]) for k in ("jp", "am", "em", "ap"))
near(Seg.cell(SR["B"]["rev"], 5).value, core26, 1e-9, "情境 B FY2026 核心淨營收")
comp = []
for j, col in enumerate((3, 4, 5)):
    ttm = V.cell(VR["ttm_rev"], col).value
    cv = ttm * psm * E["cm_adj"] / E["sh_basic"]   # 同業市值不含非控制權益：不再扣；每股用流通股數
    near(V.cell(VR["comp12"], col).value, cv, 1e-9, f"Comparable 每股（情境 {'ABC'[j]}）")
    comp.append(cv)
    # DCF 情境目標價＝(EV＋淨現金)/股數×(1+ke)−股利
    ev = V.cell(VR["ev"], col).value
    near(V.cell(VR["dcf12"], col).value, (ev + netcash) * (1 - nr_) / sh * (1 + ke) - E["dps"], 1e-9, f"DCF 目標價（情境 {'ABC'[j]}）")
w = (E["tp_wA"], E["tp_wB"], E["tp_wC"])
dcf_w = sum(wi * V.cell(VR["dcf12"], col).value for wi, col in zip(w, (3, 4, 5)))
cmp_w = sum(wi * c for wi, c in zip(w, comp))
tp = E["w_dcf"] * dcf_w + (1 - E["w_dcf"]) * cmp_w
near(vv("tp"), tp, 1e-9, "加權目標價")
up = tp / E["px"] - 1
near(vv("up"), up, 1e-9, "上檔空間")
tier = "強力買進" if up > 0.5 else "買進" if up > 0.25 else "中立" if up >= -0.25 else "放空" if up >= -0.5 else "強力放空"
gate = sum(PL.cell(PR["B"]["gate"], c).value for c in range(5, 10))
near(vv("gate"), gate, 1e-9, "收支關卡 B（FY2026–FY2030 逐年加總）")
# 收支關卡逐年：FCFF＋現金財務收支×(1−稅率)−股利；現金財務收支＝財務收支＋租賃付款×利息比例（FY2026 另扣回 earn-out 重估與權益法）
for c in range(5, 10):
    cf = PL.cell(PR["B"]["oth"], c).value + PL.cell(PR["B"]["lease"], c).value * E["li_pct"]
    near(PL.cell(PR["B"]["cfin"], c).value, cf, 1e-9, f"情境 B 現金財務收支（第 {c} 欄）")
    dd = E["dps"] if c == 5 else E["dps_f"]
    near(PL.cell(PR["B"]["gate"], c).value, PL.cell(PR["B"]["fcff"], c).value + cf * (1 - E["tax"]) - dd * PL.cell(PR["B"]["shs"], c).value, 1e-9, f"情境 B 收支（第 {c} 欄）")
want = "收支不足" if gate < 0 and tier in ("買進", "強力買進") else tier
if vv("rec") != want:
    fail.append(f"投資建議 {vv('rec')} 對程式 {want}")
_rm = json.load(open(os.path.join(HERE, "..", "data", "relmult_hist", "out", "dentsu.json"), encoding="utf-8"))["ps_stats"]
if not (_rm["min"] <= E["cm_adj"] <= _rm["max"]):
    fail.append("相對倍數超出本公司近 20 季範圍")
print(f"程式重算：β {beta:.3f}、ke {ke:.4%}、WACC {wacc:.4%}、加權目標價 {tp:.2f}、上檔 {up:+.1%}、收支關卡 B {gate:,.1f}、評等 {want}")

if "收支不足" in str(vv("rec")) and tier not in ("買進", "強力買進"):
    fail.append("收支不足只能出現在買進以上")
# 3. 恆等式
for r in rm["CHKQ"]:
    for c in (2, 3):
        v = Q.cell(r, c).value
        if isinstance(v, (int, float)) and abs(v) > 1e-6:
            fail.append(f"Q 頁第 {r} 列 {Q.cell(r, 1).value[:20]} ＝ {v}")
for s in "ABC":
    for c in range(5, 12):
        v = Seg.cell(SR[s]["chk1"], c).value
        if not isinstance(v, (int, float)) or abs(v) > 1e-6:
            fail.append(f"情境 {s} Seg 第 {c} 欄 chk1 ＝ {v}")
        v = D.cell(DR[s]["pv"] + 2, c).value
        if not isinstance(v, (int, float)) or abs(v) > 1e-6:
            fail.append(f"情境 {s} DCF 第 {c} 欄 FCFF 加總檢查 ＝ {v}")
for r in range(rm["CK"], rm["CK"] + 4):
    for c in range(3, 12):
        v = PL.cell(r, c).value
        if isinstance(v, (int, float)) and abs(v) > 1e-6:
            fail.append(f"PL 對帳第 {r} 列第 {c} 欄 ＝ {v}")
for r in (rm["GATE"] + 1, rm["TVC"] + 2):
    v = D.cell(r, 2).value
    if not isinstance(v, (int, float)) or abs(v) > 1e-6:
        fail.append(f"DCF 第 {r} 列檢查 ＝ {v}")
if abs(sum(w) - 1) > 1e-9:
    fail.append("情境權重合計不為 1")
if abs(vv("chk_w")) > 1e-6:
    fail.append("情境加權目標價與加權目標價不一致")
g = [vv(k) for k in ("gap", "gap_t", "gap_m", "gap_sbc", "gap_lev")]
if abs(g[0] - sum(g[1:])) > 1e-6:
    fail.append("DCF 與 Comparable 落差分解合計不等於落差")
# 4. 三情境排序
a, b, c = (V.cell(VR["ev"], k).value for k in (3, 4, 5))
if not (a >= b >= c):
    fail.append(f"情境 EV 排序不是 A ≥ B ≥ C：{a} {b} {c}")
# 5. README
snap = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))["source"]["version"]
if snap not in str(wb["README"]["A1"].value):
    fail.append("README 未記 Tokenomics 快照版本")
if "合理性關卡" not in str(wb["README"]["A19"].value):
    fail.append("README 缺合理性關卡")
# 6. 非公開字樣
_bf = os.environ.get("BANNED_WORDS_FILE")
BANNED = [w.strip() for w in open(_bf, encoding="utf-8") if w.strip()] if _bf and os.path.exists(_bf) else []
if not BANNED:
    print("提示：未設 BANNED_WORDS_FILE，略過非公開情境字樣掃描")
for ws in wb:
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str):
                for w_ in BANNED:
                    if w_ in cell.value:
                        fail.append(f"{ws.title}!{cell.coordinate} 含禁用字樣")
for f in extra:
    if os.path.exists(f):
        t = open(f, encoding="utf-8", errors="ignore").read()
        for w_ in BANNED:
            if w_ in t:
                fail.append(f"{os.path.relpath(f, ROOT)} 含禁用字樣")
print("電通專屬核對：" + ("全部通過" if not fail else f"失敗 {len(fail)} 項"))
for f in fail[:20]:
    print("  -", f)
sys.exit(1 if fail else 0)
