"""合約兩邊對帳、雲端 AI 營收的需求閉合、上游版本過期：只讀現行成品、只報告，不改任何模型。

用法：python3 tools/closure/check.py [--out 資料夾] [--strict]
輸出三張表（CSV）與畫面摘要；--strict 時有「不符」以 1 結束，預設不擋。
規則與已知限制見 README.md。
"""
import argparse
import csv
import re
import sys
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[2]
HERE = Path(__file__).resolve().parent
LAYERS = ("Wattonomics", "Siliconomics")
ANT_TOTAL = "K42"  # Anthropic 合約實付合計
YEARS = [2026, 2027, 2028, 2029]
_CACHE = {}


def book(co):
    if co not in _CACHE:
        files = sorted((ROOT / co / "dist").glob("*.xlsx"))
        if len(files) != 1:
            raise SystemExit(f"{co}/dist 應只有一個現行活頁簿，實際 {len(files)} 個")
        _CACHE[co] = openpyxl.load_workbook(files[0], data_only=True)
    return _CACHE[co]


def find(co, sheet, label, scenario=None):
    """依列名（A 欄或 B 欄開頭）找列；scenario 給「情境 B」時從該段標題之後開始找。"""
    ws = book(co)[sheet]
    on = scenario is None
    for row in ws.iter_rows():
        a, b = (str(row[i].value or "") for i in (0, 1))
        if not on:
            on = scenario in a[:12]
            continue
        if a.strip().startswith(label) or b.startswith(label):
            return row
    raise SystemExit(f"{co} {sheet} 找不到「{label}」；列名改了就要更新本程式")


def year_cells(co, sheet, label, scenario=None):
    """列值依最近一個含 FY2027 的表頭對到年度。"""
    row = find(co, sheet, label, scenario)
    ws = book(co)[sheet]
    for r in range(row[0].row, 0, -1):
        head = {}
        for c in ws[r]:
            m = re.match(r"FY(\d{4})", str(c.value or ""))
            if m:
                head.setdefault(int(m.group(1)), c.column - 1)
        if len(head) >= 4 and 2027 in head:
            break
    return {y: row[i].value for y, i in head.items() if isinstance(row[i].value, (int, float))}


def calendar(fy, months_before_yearend):
    """財年換日曆年：FY(y) 有 months_before_yearend 個月落在日曆年 y，其餘在 y−1（各財年內視為平均）。"""
    w = months_before_yearend / 12
    return {y: w * fy[y] + (1 - w) * fy[y + 1] for y in fy if y + 1 in fy}


def sellers():
    ora = find("oracle", "Thesis", "OCI AI 算力營收", "情境 B")
    fy = year_cells("oracle", "Thesis", "OCI AI 算力營收", "情境 B")
    h1, h2 = ora[2].value, ora[3].value  # FY27 上半年（2026-06～11）、下半年（2026-12～2027-05）
    cy_ora = calendar({k: v for k, v in fy.items() if k >= 2028}, 5)
    cy_ora[2027] = h2 * 5 / 6 + fy[2028] * 7 / 12
    cy_ora[2026] = h1 + h2 / 6  # 不含 2026 年 1～5 月：模型沒有拆出這段，所以 2026 年是下限
    return {
        "Microsoft Azure AI": calendar(year_cells("microsoft", "Thesis", "Azure AI 營收", "情境 B"), 6),
        "Amazon AWS AI": year_cells("amazon", "Thesis", "AWS AI 營收", "情境 B"),
        "Google Cloud AI": year_cells("alphabet", "Thesis", "Cloud AI 營收＝"),
        "SpaceX 對外雲端": year_cells("spacex", "Seg", "SI 對外雲端服務", "情境 B"),
        "Oracle OCI AI": cy_ora,
        "CoreWeave": year_cells("coreweave", "Thesis", "AI 雲端營收", "情境 B"),
        "Nebius": year_cells("nebius", "Thesis", "AI 雲端營收", "情境 B"),
    }


def paid(co, ids):
    out = dict.fromkeys(YEARS, 0.0)
    for i in ids:
        row = find(co, "Cost", i)
        for k, y in enumerate(YEARS):
            out[y] += row[4 + k].value or 0  # Cost 頁：D 欄＝2025，E 欄＝2026
    return out


def closure():
    sell = sellers()
    oai = paid("openai", ["K09", "K10", "K11", "K12", "K13"])
    ant = paid("anthropic", ["K31", "K32", "K34", "K35", "K37"])
    # 上限讀法：兩家模型商的全部算力現金支出都算付給這七家（含 Broadcom、Cerebras 與未歸屬餘額）
    top = {y: (find("openai", "Cost", "K15")[4 + i].value or 0) + (find("anthropic", "Cost", ANT_TOTAL)[4 + i].value or 0)
           for i, y in enumerate(YEARS)}
    rows = []
    for y in YEARS:
        s = sum(v[y] for v in sell.values())
        rows.append({"年": y, **{k: v[y] for k, v in sell.items()}, "七家合計": s, "OpenAI 付款": oai[y],
                     "Anthropic 付款": ant[y], "其他客戶必須買": s - oai[y] - ant[y],
                     "其他客戶必須買（兩家全部合約都付給七家）": s - top[y]})
    return rows



def contracts():
    sell = sellers()
    special = {"cy2027_oracle": sell["Oracle OCI AI"][2027], "cy2027_msft": sell["Microsoft Azure AI"][2027]}
    out = []
    for r in csv.DictReader(open(HERE / "contracts.csv", encoding="utf-8")):
        sh, lab, col = r["buyer_ref"].split("|")
        b = find(r["buyer"], sh, lab)[ord(col) - 65].value
        p = r["seller_ref"].split("|")
        if p[2] in special:
            s = special[p[2]]
        elif r["seller"] == "alphabet":
            s = sell["Google Cloud AI"][2027]
        else:
            s = float(find(r["seller"], p[0], p[1])[ord(p[2]) - 65].value) * float(p[3])
        ratio = b / s
        bad = abs(ratio - 1) > float(r["limit"]) if r["rule"] == "same" else ratio > float(r["limit"])
        out.append({"合約": r["key"], "買方 2027": b, "賣方 2027": s, "買方÷賣方": ratio,
                    "判定": "不符" if bad else "通過", "說明": r["note"]})
    return out


def key(v):
    return tuple(int(x) for x in v.split("."))


def cited(f):
    """一個活頁簿的文字中引用到的各層最新版本（README、Sens 不看：只是歷史說明）。"""
    seen = {k: set() for k in LAYERS}
    wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
    for ws in wb:
        if ws.title in ("README", "Sens"):
            continue
        for row in ws.iter_rows(values_only=True):
            for x in row:
                if isinstance(x, str) and "nomics" in x:
                    for k in LAYERS:
                        seen[k] |= set(re.findall(k + r"(?:_snapshot)?[_ ]v?(\d+\.\d+(?:\.\d+)?)", x, re.I))
    wb.close()
    return f.parts[-3], {k: max(v, key=key) for k, v in seen.items() if v}


def stale():
    """引用的最新版低於現行版就列出；只表示對帳頁或說明用了舊版，不代表模型輸入用錯。"""
    cur = {k: re.search(r"v([\d.]+\d)", (ROOT / k.lower() / "data" / "CURRENT_SNAPSHOT").read_text()).group(1) for k in LAYERS}
    files = [f for f in sorted(ROOT.glob("*/dist/*.xlsx")) if f.parts[-3] not in {k.lower() for k in LAYERS}]
    with ProcessPoolExecutor() as ex:
        found = list(ex.map(cited, files))
    return [{"公司": co, "上游": k, "引用的最新版": v, "現行版": cur[k]}
            for k in LAYERS for co, d in found for kk, v in d.items() if kk == k and key(v) < key(cur[k])]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out")
    ap.add_argument("--strict", action="store_true")
    a = ap.parse_args()
    tables = {"合約兩邊對帳": contracts(), "雲端需求閉合": closure(), "上游版本過期": stale()}
    for name, rows in tables.items():
        print(f"\n## {name}")
        for r in rows:
            print("；".join(f"{k} {v:.2f}" if isinstance(v, float) else f"{k} {v}" for k, v in r.items()))
        if a.out and rows:
            Path(a.out).mkdir(parents=True, exist_ok=True)
            with open(Path(a.out) / f"{name}.csv", "w", newline="", encoding="utf-8-sig") as f:
                w = csv.DictWriter(f, rows[0].keys())
                w.writeheader()
                w.writerows(rows)
    c = tables["雲端需求閉合"]
    k = "其他客戶必須買"
    print(f"\n其他客戶 2026→2029 年複合成長必須是 {(c[3][k] / c[0][k]) ** (1 / 3) - 1:.0%}")
    if a.strict and any(r["判定"] == "不符" for r in tables["合約兩邊對帳"]):
        sys.exit(1)


if __name__ == "__main__":
    main()
