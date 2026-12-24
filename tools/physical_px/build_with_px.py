"""以最新收盤重建實體 AI 個股模型（2026-12-21）。

用法：python3 tools/physical_px/build_with_px.py <資料夾> [建置程式的參數...]
  資料夾＝physical_ai 底下的名稱；該資料夾要有 px_inputs.json（tools/physical_px/make_px_inputs.py 產生）。

做法：與 tools/weekly_px 相同，建置程式裡寫的價格是 2026-11-20 錨點，不改原始碼；本程式在建置程式每次存檔
（openpyxl Workbook.save，含敏感度案例與最後成品）之前呼叫 tools/weekly_px/hook.apply，把 px_inputs.json 列的格換成最新收盤。
最新收盤：markets/prices/closes_latest.csv（AI 算力地圖每週換價）＋ physical_ai/map/data/prices.csv（實體 AI 地圖每週換價）＋
tools/physical_px/peer_prices.csv（兩張地圖都沒有、只在模型裡當同業或子公司的代號；同代號以較新者為準）。
px_inputs.json 列的代號在三份收盤檔都找不到時直接報錯停下，不再靜默沿用 11-20 錨點（2026-12-22）。
被 tools/physical_px 隔離（沿用舊收盤）的代號，prices.csv 仍是舊值，本程式照用，所以不會換到可疑價格。
敏感度案例改過的格（值不再等於錨點）由 hook 略過，保留案例值；讀回 LibreOffice 重算檔再存的步驟同樣略過（已換過價）。
"""
import csv, glob, json, os, runpy, sys, tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def merged_closes():
    px = {}
    for r in csv.DictReader(open(os.path.join(ROOT, "markets", "prices", "closes_latest.csv"), encoding="utf-8")):
        px[r["symbol"]] = (r["currency"], r["date"], r["close"])
    for p in (("physical_ai", "map", "data", "prices.csv"), ("tools", "physical_px", "peer_prices.csv")):
        for r in csv.DictReader(open(os.path.join(ROOT, *p), encoding="utf-8")):
            if r.get("yahoo") and r.get("close") and (r["yahoo"] not in px or r["date"] >= px[r["yahoo"]][1]):
                px[r["yahoo"]] = (r["ccy"], r["date"], r["close"])
    f = tempfile.NamedTemporaryFile("w", suffix="_closes.csv", delete=False, encoding="utf-8", newline="")
    w = csv.writer(f)
    w.writerow(["symbol", "currency", "date", "close"])
    for s in sorted(px):
        w.writerow([s, *px[s]])
    f.close()
    return f.name


def missing_symbols(folder, closes):
    """px_inputs.json 列了、收盤檔卻沒有的代號（這些格會停在 2026-11-20 錨點）。"""
    man = json.load(open(os.path.join(ROOT, "physical_ai", folder, "px_inputs.json"), encoding="utf-8"))
    have = {r["symbol"] for r in csv.DictReader(open(closes, encoding="utf-8"))}
    need = {man.get("own_symbol")} | {i.get("symbol") for i in man["items"]} | {s["symbol"] for i in man["items"] for s in i.get("subs", [])}
    return sorted(s for s in need - {None} if s not in have)


def main():
    folder = sys.argv[1]
    script = os.path.join(ROOT, "physical_ai", folder, f"build_{folder}.py")
    if not os.path.exists(script):      # 少數模型的建置程式用股票代號命名（build_rrx.py）；只有一支時才採用
        alt = glob.glob(os.path.join(ROOT, "physical_ai", folder, "build_*.py"))
        script = alt[0] if len(alt) == 1 else script
    if not os.path.exists(os.path.join(ROOT, "physical_ai", folder, "px_inputs.json")):
        sys.exit(f"physical_ai/{folder}/px_inputs.json 不存在（先跑 tools/physical_px/make_px_inputs.py）")
    os.environ.setdefault("WEEKLY_PX_FILE", merged_closes())
    miss = missing_symbols(folder, os.environ["WEEKLY_PX_FILE"])
    if miss:
        sys.exit(f"physical_ai/{folder}：收盤檔沒有 {'、'.join(miss)}；請加進 tools/physical_px/peer_prices.csv（不沿用 11-20 舊價）")
    os.environ.setdefault("WEEKLY_PX_LABEL", "markets/prices/closes_latest.csv 與 physical_ai/map/data/prices.csv")
    sys.path.insert(0, os.path.join(ROOT, "tools", "weekly_px"))
    import hook
    import openpyxl.workbook.workbook as W
    orig = W.Workbook.save
    log = []

    def save(self, filename):
        if "In" in self.sheetnames:
            log.extend(hook.apply(self, f"physical_ai/{folder}"))
        return orig(self, filename)

    W.Workbook.save = save
    sys.argv = [script] + sys.argv[2:]
    sys.path.insert(0, os.path.dirname(script))
    try:
        runpy.run_path(script, run_name="__main__")
    finally:
        moved = sorted({(x[0], x[1], x[2], x[3] if len(x) > 3 else "") for x in log})
        print(f"[build_with_px] {folder}：換價 {len(moved)} 格（收盤檔 {os.environ['WEEKLY_PX_FILE']}）", file=sys.stderr)


if __name__ == "__main__":
    main()
