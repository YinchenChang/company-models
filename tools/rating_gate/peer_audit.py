"""同業倍數有沒有跟著每週收盤換（價格更新關卡的補充；2026-12-26）。

px_audit.py 只看每檔模型自己的現價與目標價日期，看不到「同業倍數停在頁面日」。本程式掃描 physical_ai/*/px_inputs.json 接入的模型：
In 頁的倍數列（本益比、EV ÷ 營收、EV/EBITDA…）與 Comp 頁的同業表，凡是寫了某家上市公司的代號、值又是寫死的，
卻不在該模型的換價清單裡，就列為「同業停在舊價」；已在清單的格，另核對成品裡真的是最新收盤。另查 tools/physical_px/peer_prices.csv 是否有落後其他代號一週以上的收盤。

只讀、只報告。已知且有理由不換的列登記在 data/peer_exempt.csv（資料夾、鍵、理由）。
用法：python3 tools/rating_gate/peer_audit.py        （有未登記的列時結束碼 1）
"""
import csv, datetime as dt, glob, json, os, re, sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path[:0] = [os.path.join(ROOT, "tools", "weekly_px"), os.path.join(ROOT, "tools", "physical_px")]
import hook  # noqa: E402
from build_with_px import merged_closes  # noqa: E402

PX = {r["symbol"]: (float(r["close"]), r["date"]) for r in csv.DictReader(open(merged_closes(), encoding="utf-8"))}
MULT = re.compile(r"P/E|本益比|P/S|EV ?[/÷]")
NOISE = re.compile(r"P/E|P/S|EV|EBITDA?|EBIT|NOPAT|NTM|TTM|EPS|FY\d+|20\d\d|USD|HKD|GAAP|IFRS|DCF|PEG|ITS|IAS|RONIC|HVAC|WACC|AMPC|CPO|EMB|FSD|SDI|LG|HL|KION|NEC|ABB|SMC|THK|SKF|NSK")
TICK = re.compile(r"(?<![A-Za-z0-9])(?:[A-Z]{2,5}(?:-[A-Z])?|\d{4,6}|[A-Z0-9-]+\.(?:HK|T|KS|SZ|SS|TW|TWO|DE|ST|SW|PA|L|OL))(?![A-Za-z0-9])")
NAMES = re.compile(r"(?<![A-Za-z_])[A-Za-z_][A-Za-z_0-9]*!?")


def hard_coded(v):
    """值是寫死的數字，或公式裡只有數字（沒有引用別列）。"""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return True
    return isinstance(v, str) and v.startswith("=") and not NAMES.search(v[1:]) and re.search(r"\d", v) is not None


def scan(folder):
    base = os.path.join(ROOT, "physical_ai", folder)
    man = json.load(open(os.path.join(base, "px_inputs.json"), encoding="utf-8"))
    hooked = {(i["sheet"], i["cell"]) for i in man["items"] if i["kind"] in ("value", "scale", "sub")}
    book = glob.glob(os.path.join(base, "dist", "*.xlsx"))
    if len(book) != 1:
        return [(folder, "dist", f"有 {len(book)} 本活頁簿，無法判斷", "")]
    wb = openpyxl.load_workbook(book[0])
    out = []
    for row in wb["In"].iter_rows():
        c = {x.column_letter: x for x in row if x.value is not None}
        if not {"A", "B", "E"} <= set(c):
            continue
        lab = str(c["B"].value)
        if MULT.search(lab) and TICK.search(NOISE.sub("", lab)) and hard_coded(c["E"].value) and ("In", c["E"].coordinate) not in hooked:
            out.append((folder, str(c["A"].value), lab[:70], str(c["E"].value)[:40]))
    # 已在換價清單的格，成品裡要真的是最新收盤（換價程式找不到錨點時會略過該格，不報錯；2026-12-26：輸入表仍是舊值時就是這樣）
    for i in man["items"]:
        if i["kind"] != "sub":
            continue
        f = str(wb[i["sheet"]][i["cell"]].value)
        for s in i["subs"]:
            now = PX.get(s["symbol"])
            if now and not hook.same(now[0], s["anchor_close"]) and not any(hook.same(m.group(0), now[0] * s.get("unit", 1)) or hook._near(m.group(0), now[0] * s.get("unit", 1)) for m in hook._TOK.finditer(f)):
                out.append((folder, i["cell"], f"{s['symbol']} 已在換價清單，成品卻不是 {now[1]} 收盤 {now[0]:g}", f[:60]))
    if "Comp" in wb.sheetnames:
        ws = wb["Comp"]
        for r in range(5, ws.max_row + 1):
            tk, px, med = (ws.cell(r, k).value for k in (2, 3, 10))
            if isinstance(tk, str) and TICK.fullmatch(tk.strip()) and isinstance(px, (int, float)) and med == "是" and ("Comp", f"C{r}") not in hooked:
                out.append((folder, tk.strip(), f"Comp 頁同業：{ws.cell(r, 1).value}", f"{px}（{ws.cell(r, 4).value}）"))
    return out


def stale_peers():
    rows = list(csv.DictReader(open(os.path.join(ROOT, "tools", "physical_px", "peer_prices.csv"), encoding="utf-8")))
    new = max(dt.date.fromisoformat(r["date"]) for r in rows)
    return [r for r in rows if (new - dt.date.fromisoformat(r["date"])).days > 7]


def main():
    ex = {(r["folder"], r["key"]): r["reason"] for r in csv.DictReader(open(os.path.join(HERE, "data", "peer_exempt.csv"), encoding="utf-8"))}
    folders = sorted(os.path.basename(os.path.dirname(p)) for p in glob.glob(os.path.join(ROOT, "physical_ai", "*", "px_inputs.json")))
    hits = [h for f in folders for h in scan(f)]
    bad = [h for h in hits if (h[0], h[1]) not in ex]
    print(f"掃描 {len(folders)} 檔模型：同業停在舊價 {len(bad)} 列，已登記不換 {len(hits) - len(bad)} 列")
    for h in bad:
        print("停在舊價", *h, sep="｜")
    old = stale_peers()
    for r in old:
        print("同業收盤過舊", r["yahoo"], r["date"], sep="｜")
    return 1 if bad or old else 0


if __name__ == "__main__":
    sys.exit(main())
