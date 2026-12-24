#!/usr/bin/env python3
"""ADP 個股模型專屬核對：
1. 無錯誤值（#… 或 Err:）。
2. 成品值＝程式值：(a) tools/textdb/engine.py 照活頁簿公式文字由 repo 程式整本重算，逐格對照 LibreOffice 存下的值（相對誤差 ≤ 1e-9）；
   (b) 本檔以 data/inputs/in.csv 與成品 In 頁基準欄，獨立重算幾個關鍵數字（股權成本、評價股數、同業中位 P/S、Comparable 每股、加權目標價、上檔空間、評等），與 Val 頁比對。
3. 命題恆等式：營收線（雇主服務核心＋客戶資金利息＋PEO）＝營收、命題子列、兩分部＋其他＝營收（PL 各情境 chk／chk2／chk3 列）；Thesis chk 列為零；客戶資金利息＝餘額 × 收益率 × 1000（FY2028 起）；情境權重合計 1；落差分解合計等於落差。
4. 三情境分化：情境 EV 排序 A ≥ B ≥ C。
5. README 記 Tokenomics 快照版本、合理性關卡診斷與終值自洽。
6. 公開 repo：不含非公開情境字樣（清單由環境變數 BANNED_WORDS_FILE 指定，一行一詞；清單本身不進 repo）。
用法：python3 check_adp.py <成品.xlsx> [rowmap.json]
"""
import csv
import json
import os
import statistics
import subprocess
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
x = sys.argv[1]
rm = json.load(open(sys.argv[2], encoding="utf-8")) if len(sys.argv) > 2 else None
wb = openpyxl.load_workbook(x, data_only=True)
fail = []

# 1. 錯誤值
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:")):
                fail.append(f"{ws.title}!{c.coordinate} {c.value}")

# 2a. repo 程式整本重算 vs LibreOffice 存下的值
eng = subprocess.run([sys.executable, os.path.join(ROOT, "tools", "textdb", "engine.py"), x, "--show", "5"], capture_output=True, text=True)
print("engine.py：" + (eng.stdout.strip().splitlines()[-1] if eng.stdout.strip() else eng.stderr.strip()[-200:]))
if eng.returncode != 0:
    fail.append("engine.py 重算與成品值不一致或有不支援寫法：" + eng.stdout.strip()[-300:])

# 2b. 獨立重算關鍵數字
In, V = wb["In"], wb["Val"]
E = {}
for r in range(1, In.max_row + 1):
    k = In.cell(r, 1).value
    if isinstance(k, str) and k:
        E[k] = In.cell(r, 5).value
csvv = {}
for row in csv.DictReader(open(os.path.join(HERE, "data", "inputs", "in.csv"), encoding="utf-8")):
    v = row["value"]
    try:
        csvv[row["name"]] = float(v)
    except ValueError:
        pass
n_cmp = 0
for k, v in csvv.items():
    if k in E and isinstance(E[k], (int, float)):
        n_cmp += 1
        if abs(E[k] - v) > 1e-9 * max(1, abs(v)):
            fail.append(f"In 頁 {k}＝{E[k]} 與 in.csv {v} 不同")
print(f"in.csv 數值列對成品 In 頁：比對 {n_cmp} 列")


def vrow(lab):
    for r in range(1, V.max_row + 1):
        if str(V.cell(r, 1).value or "").startswith(lab):
            return r
    fail.append(f"找不到 Val 列：{lab}")
    return None


def near(a, b, tol, what):
    if a is None or b is None or abs(a - b) > tol * max(1.0, abs(b)):
        fail.append(f"{what}：成品 {a} 對程式 {b}")


ke = E["rf"] + E["beta"] * E["erp"]
near(V.cell(vrow("股權成本 ke"), 2).value, ke, 1e-9, "股權成本 ke")
opt = max(0.0, E["opt_n"] * (1 - E["opt_k"] / E["px"])) if "opt_k" in E else None
shv = V.cell(vrow("評價股數合計"), 2).value
if opt is not None:
    near(shv, E["sh_basic"] + (E["rsu_dil"] + E["prsu"]) * (1 - E["forfeit"]) + opt, 1e-9, "評價股數（流通＋RSU＋選擇權庫藏股法）")
peers = [E[k] for k in E if k.startswith("psp_")]
near(E["ps_peer"], statistics.median(peers), 1e-9, f"同業中位 P/S（{len(peers)} 家）")
rc = vrow("主腿每股價值")
rt = vrow("目標時點 TTM 營收")
for j, col in enumerate((2, 3, 4)):
    near(V.cell(rc, col).value, E["ps_peer"] * E["rel_mult"] * V.cell(rt, col).value / E["sh_basic"], 1e-9, f"Comparable 每股（情境 {'ABC'[j]}）")
ntm = E["g_own"]
near(E["rel_mult"], max(E["rm_min"], min(E["rm_max"], (E["rm_ps"] * E["rm_psgh"] * ntm / E["rm_pg"]) ** 0.5)), 1e-9, "相對倍數係數（未來 12 個月成長比、夾在歷史區間）")
ds = [r for r in range(1, V.max_row + 1) if str(V.cell(r, 1).value or "").startswith("每股價值：")]
near(V.cell(ds[1], 3).value, V.cell(ds[0], 3).value * (1 + ke) ** E["t_tgt"] - E["dps_q2"] - 4 * E["dps_new"], 1e-9, "DCF 目標時點每股（情境 B，扣期間股利）")
cmp_w = E["tp_wA"] * V.cell(rc, 2).value + E["tp_wB"] * V.cell(rc, 3).value + E["tp_wC"] * V.cell(rc, 4).value
near(V["B7"].value, cmp_w, 1e-9, "Comparable 目標價（情境加權）")
tp = E["w_dcf"] * V["B6"].value + (1 - E["w_dcf"]) * V["B7"].value
near(V["B8"].value, tp, 1e-9, "加權目標價")
up = tp / E["px"] - 1
near(V.cell(vrow("上檔空間：加權目標價"), 2).value, up, 1e-9, "上檔空間")
tier = "強力買進" if up > 0.5 else "買進" if up > 0.25 else "中立" if up >= -0.25 else "放空" if up >= -0.5 else "強力放空"
rec = V.cell(vrow("投資建議"), 2).value
gate = V.cell(vrow("入不敷出判定用"), 2).value
want = "收支不足" if gate < 0 and tier in ("買進", "強力買進") else tier
if rec != want:
    fail.append(f"投資建議 {rec} 對程式 {want}")
print(f"程式重算：ke {ke:.4%}、加權目標價 {tp:.2f}、上檔 {up:+.1%}、評等 {want}")

# 3. 恆等式
if rm:
    PL, T = wb["PL"], wb["Thesis"]
    for s in "ABC":
        pb, tb = rm["PB"][s], rm["TB"][s]
        for c in range(3, 13):
            for k in ("chk", "chk2", "chk3"):
                v = PL.cell(pb[k], c).value
                if not isinstance(v, (int, float)) or abs(v) > 1e-6:
                    fail.append(f"情境 {s} PL 第 {c} 欄 {k} ＝ {v}")
        for c in range(6, 13):
            v = T.cell(tb["chk"], c).value
            if v is not None and abs(v) > 1e-6:
                fail.append(f"情境 {s} Thesis 第 {c} 欄 恆等式 ＝ {v}")
            a = PL.cell(pb["coreai"], c).value + PL.cell(pb["airev"], c).value - PL.cell(pb["core"], c).value
            if abs(a) > 1e-6:
                fail.append(f"情境 {s} PL 第 {c} 欄 雇主服務核心子列 ＝ {a}")
        for c in range(7, 13):
            fhc = T.cell(tb["bal"], c).value * T.cell(tb["yld"], c).value * 1000
            if abs(fhc - T.cell(tb["fhc"], c).value) > 1e-6 * max(1, fhc):
                fail.append(f"情境 {s} Thesis 第 {c} 欄 客戶資金利息 ≠ 餘額 × 收益率")
    # 程式獨立重算：情境 B 客戶資金收益率路徑
    yb = E["q_yld"]
    for j, c in enumerate(range(7, 13)):
        yb = yb + E["roll"] * (E["rr_B"] - yb)
        near(T.cell(rm["TB"]["B"]["yld"], c).value, yb, 1e-9, f"情境 B 收益率（第 {c} 欄）")
if abs(E["tp_wA"] + E["tp_wB"] + E["tp_wC"] - 1) > 1e-9:
    fail.append("情境權重合計不為 1")
g = [V.cell(vrow(l), 2).value for l in ("DCF 與 Comparable 落差", "落差分解 1", "落差分解 2", "落差分解 3", "落差分解 4")]
g = [float(v) for v in g]
if abs(g[0] - sum(g[1:])) > 1e-6:
    fail.append("DCF 與 Comparable 落差分解合計不等於落差")
# 4. 三情境排序
r = vrow("終值假設自洽檢查 2")
a, b, c = (V.cell(r, k).value for k in (2, 3, 4))
if not (a >= b >= c):
    fail.append(f"情境 EV 排序不是 A ≥ B ≥ C：{a} {b} {c}")
# 5. README
snap = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.5.json"), encoding="utf-8"))["source"]["version"]
if snap not in str(wb["README"]["A1"].value):
    fail.append("README 未記 Tokenomics 快照版本")
if "合理性關卡診斷" not in str(wb["README"]["A30"].value):
    fail.append("README 缺合理性關卡診斷")
if "終值自洽" not in str(wb["README"]["A30"].value):
    fail.append("README 診斷缺終值自洽")
# 6. 非公開字樣
_bf = os.environ.get("BANNED_WORDS_FILE")
BANNED = [w.strip() for w in open(_bf, encoding="utf-8") if w.strip()] if _bf and os.path.exists(_bf) else []
if not BANNED:
    print("提示：未設 BANNED_WORDS_FILE，略過非公開情境字樣掃描")
for ws in wb:
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str):
                for w in BANNED:
                    if w in cell.value:
                        fail.append(f"{ws.title}!{cell.coordinate} 含禁用字樣")
print("ADP 專屬核對：" + ("全部通過" if not fail else f"失敗 {len(fail)} 項"))
for f in fail[:20]:
    print("  -", f)
sys.exit(1 if fail else 0)
