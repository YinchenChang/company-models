#!/usr/bin/env python3
"""全批更新用：由統一的收盤檔與同業基本資料檔，產生每家公司的同業現價檔（工作單 G14，2026-12-03）。

讀：data/px/closes_<日期>.csv（收盤）、data/px/peer_fundamentals_<日期>.csv（股數、最新 TTM 營收）
寫：data/relmult_hist/peer_ps.d/<日期>/<slug>.csv（欄位同 peer_ps_20261113.csv；每家＝本公司＋各群組同業）
接著對每家執行 peer_ps_current.py --date <日期> --company <slug>，寫 out/peer_ps_<日期>_<slug>.json。

用法（在 software_ai/ 下）：python3 data/tools/make_peer_ps_batch.py --date 20261202 [--company <slug>]
P/S＝收盤 × 股數 ÷ 最新 TTM 營收（Derived）。股數或 TTM 營收缺者該列 P/S 留空（peer_ps_current 視為缺口，不納入中位數）。
已存在的 <slug>.csv 不覆寫（個別公司自行調整同業名單後的檔案優先）；加 --force 才覆寫。
"""
import argparse, csv, importlib.util, os, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))
SW = os.path.dirname(os.path.dirname(HERE))
DATA = os.path.join(SW, "data")
spec = importlib.util.spec_from_file_location("relmult_hist", os.path.join(HERE, "relmult_hist.py"))
RH = importlib.util.module_from_spec(spec); spec.loader.exec_module(RH)
HDR = ["代號", "幣別", "價格日", "收盤價", "股數（百萬）", "市值（百萬，幣別同左）", "最新 TTM 營收（百萬）", "P/S", "價格來源",
       "TTM 營收季末", "TTM 營收來源", "擷取日", "標記"]


def num(x):
    try:
        return float(str(x).replace(",", ""))
    except ValueError:
        return None


def main():
    ap = argparse.ArgumentParser(); ap.add_argument("--date", required=True); ap.add_argument("--company"); ap.add_argument("--force", action="store_true")
    A = ap.parse_args()
    px = {r["代號"]: r for r in csv.DictReader(open(os.path.join(DATA, "px", f"closes_{A.date}.csv"), encoding="utf-8-sig"))}
    fu = {r["代號"]: r for r in csv.DictReader(open(os.path.join(DATA, "px", f"peer_fundamentals_{A.date}.csv"), encoding="utf-8-sig"))}
    outdir = os.path.join(DATA, "relmult_hist", "peer_ps.d", A.date); os.makedirs(outdir, exist_ok=True)
    names = [A.company] if A.company else sorted(RH.COMPANIES)
    for name in names:
        tk, groups = RH.COMPANIES[name]
        ticks = [tk] + [t for g in groups.values() for t in g]
        seen, rows = set(), []
        for t in ticks:
            if t in seen:
                continue
            seen.add(t)
            if t not in px or t not in fu:
                raise SystemExit(f"{name}：代號 {t} 不在收盤檔或基本資料檔")
            p, f = px[t], fu[t]
            close, sh, rev = num(p["收盤價"]), num(f["股數（百萬）"]), num(f["最新 TTM 營收（百萬）"])
            mc = close * sh if (close and sh) else None
            ps = round(mc / rev, 4) if (mc and rev) else None
            flag = "Derived（市值＝收盤×股數；P/S＝市值÷TTM 營收）"
            if p["幣別"] != f["幣別"]:
                raise SystemExit(f"{name}：{t} 收盤幣別 {p['幣別']} 與基本資料幣別 {f['幣別']} 不同")
            if f.get("備註"):
                flag += "；" + f["備註"]
            if ps is None:
                flag += "；缺股數或 TTM 營收，P/S 留空"
            rows.append([t, p["幣別"], p["價格日"], p["收盤價"], f["股數（百萬）"], round(mc, 1) if mc else "", f["最新 TTM 營收（百萬）"],
                         ps if ps is not None else "", f"data/px/closes_{A.date}.csv（{p['來源']}）；股數：{f['股數來源']}",
                         f["TTM 營收季末"], f["TTM 營收來源"], f["擷取日"], flag])
        dst = os.path.join(outdir, name + ".csv")
        if os.path.exists(dst) and not A.force:
            print("保留既有", dst)
        else:
            with open(dst, "w", newline="", encoding="utf-8-sig") as fh:
                w = csv.writer(fh); w.writerow(HDR); w.writerows(rows)
        subprocess.run([sys.executable, os.path.join(HERE, "peer_ps_current.py"), "--date", A.date, "--company", name],
                       check=True, cwd=SW, stdout=subprocess.DEVNULL)
    print("完成", len(names), "家")


if __name__ == "__main__":
    main()
