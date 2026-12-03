#!/usr/bin/env python3
"""每週換價的獨立核對（software_ai）：不看各公司建置程式，只讀成品（地圖擷取檔）與資料檔，自己重算。

前置：software_ai/map/extract_models.py 已對換價後的成品重跑（data/models_extract.json）。
逐家檢查：
  1. 成品現價＝data/px/closes_<最新>.csv 該代號收盤，價格日相同；
  2. 加權目標價＝0.5 × DCF ＋ 0.5 × Comparable；上檔空間＝加權目標價 ÷ 現價 − 1；
  3. 估值評等＝上檔空間依界線 ±25%／±50% 的分級；
  4. 成品沒有錯誤值（#REF! 等）；
  5. （有 --old 時）與換價前比較：現價有變而目標價完全沒變者列警告（可能有輸入沒跟到）。
輸出：Markdown 報告（--report）與每家結果 json（--json）；任何一家不過 → 結束碼 1，報告列出是哪幾家（只隔離那幾家，不擋其他家）。
用法：python3 verify.py [--only a,b] [--skip a,b] [--report r.md] [--json r.json] [--old 舊的 models_extract.json]
"""
import argparse, csv, glob, json, os, re, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
SW = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
ROOT = os.path.dirname(SW)
ERR = ("#REF!", "#NAME?", "#DIV/0!", "#VALUE!", "#N/A", "#NUM!", "#NULL!", "Err:")


def grade(u):
    return "強力買進" if u >= 0.5 else "買進" if u >= 0.25 else "中立" if u > -0.25 else "放空" if u > -0.5 else "強力放空"


def close_enough(a, b, tol=1e-6):
    return abs(a - b) <= tol * max(1.0, abs(a), abs(b))


def main():
    ap = argparse.ArgumentParser(); ap.add_argument("--only"); ap.add_argument("--skip"); ap.add_argument("--report"); ap.add_argument("--json"); ap.add_argument("--old")
    A = ap.parse_args()
    T = json.load(open(os.path.join(HERE, "targets.json"), encoding="utf-8"))["targets"]
    d = sorted(re.search(r"closes_(\d{8})\.csv$", p).group(1) for p in glob.glob(os.path.join(SW, "data", "px", "closes_*.csv")))[-1]
    px = {r["代號"]: r for r in csv.DictReader(open(os.path.join(SW, "data", "px", f"closes_{d}.csv"), encoding="utf-8-sig"))}
    def models(path):
        ms = json.load(open(path, encoding="utf-8"))["models"]
        return {m["folder"]: m for m in (ms.values() if isinstance(ms, dict) else ms)}
    ME = models(os.path.join(SW, "map", "data", "models_extract.json"))
    OLD = models(A.old) if A.old else {}
    only = set(A.only.split(",")) if A.only else None; skip = set(A.skip.split(",")) if A.skip else set()
    res, bad = {}, 0
    for s in sorted(T):
        if (only and s not in only) or s in skip:
            continue
        m = ME.get(s); errs, warns = [], []
        v = lambda k: (m.get(k) or {}).get("value") if m else None
        if not m or m.get("status") != "ok":
            errs.append("地圖擷取不到這家的成品")
        else:
            p, dcf, comp, tp, up, rt = v("price"), v("dcf"), v("comp"), v("tp"), v("upside"), v("rating")
            cands = [px[c] for c in (T[s]["code"], T[s]["code"] + "_DE") if c in px]
            hit = [r for r in cands if p is not None and close_enough(float(r["收盤價"]), p, 5e-5)]
            if not hit:
                errs.append(f"現價 {p} ≠ 收盤檔 {[(r['代號'], r['收盤價']) for r in cands]}")
            elif (m["price"].get("date") or "")[:10] != hit[0]["價格日"]:
                errs.append(f"價格日 {m['price'].get('date')} ≠ 收盤檔 {hit[0]['價格日']}")
            if None in (dcf, comp, tp, up, p):
                errs.append("DCF／Comparable／加權目標價／上檔空間有缺值")
            else:
                if not close_enough(tp, 0.5 * dcf + 0.5 * comp, 1e-6):
                    errs.append(f"加權目標價 {tp:.4f} ≠ 0.5×{dcf:.4f}＋0.5×{comp:.4f}")
                if abs(up - (tp / p - 1)) > 1e-6:
                    errs.append(f"上檔空間 {up:.6f} ≠ {tp / p - 1:.6f}")
                if rt != grade(up):
                    errs.append(f"估值評等 {rt} ≠ 依上檔空間 {up:+.1%} 的分級 {grade(up)}")
                for b in (-0.5, -0.25, 0.25, 0.5):
                    if abs(up - b) < 0.03:
                        warns.append(f"距評等邊界 {b:+.0%} 只有 {abs(up - b) * 100:.1f} 個百分點")
            x = os.path.join(ROOT, m["xlsx"])
            wb = openpyxl.load_workbook(x, data_only=True, read_only=True)
            ne = [f"{ws.title}!{c.coordinate}" for ws in wb.worksheets for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith(ERR)]
            if ne:
                errs.append(f"錯誤值 {len(ne)} 格，例 {ne[:3]}")
            o = OLD.get(s)
            if o and not errs:
                ov = lambda k: (o.get(k) or {}).get("value")
                if ov("price") and not close_enough(ov("price"), p) and ov("tp") and close_enough(ov("tp"), tp, 1e-9):
                    warns.append("現價有變但加權目標價完全沒變（請確認同業 P/S 與目標時點有跟到）")
        o = OLD.get(s) or {}
        res[s] = {"ok": not errs, "errors": errs, "warnings": warns,
                  "price": v("price"), "tp": v("tp"), "upside": v("upside"), "rating": v("rating"), "rec": v("rec"),
                  "old_price": (o.get("price") or {}).get("value"), "old_tp": (o.get("tp") or {}).get("value"), "old_upside": (o.get("upside") or {}).get("value"), "old_rating": (o.get("rating") or {}).get("value")}
        bad += bool(errs)
    if A.json:
        json.dump({"px_date": d, "results": res}, open(A.json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    f2 = lambda x: "—" if x is None else f"{x:,.2f}"; pc = lambda x: "—" if x is None else f"{x:+.1%}"
    L = [f"# 每週換價核對（software_ai）｜收盤檔 {d}", "", f"核對 {len(res)} 家，未過 {bad} 家。", "",
         "| 公司 | 現價 前→後 | 加權目標價 前→後 | 上檔 前→後 | 評等 前→後 | 結果 |", "|---|---|---|---|---|---|"]
    for s, r in res.items():
        chg = "" if not r["old_rating"] or r["old_rating"] == r["rating"] else "（**評等變動**）"
        L.append(f"| {s} | {f2(r['old_price'])}→{f2(r['price'])} | {f2(r['old_tp'])}→{f2(r['tp'])} | {pc(r['old_upside'])}→{pc(r['upside'])} | {r['old_rating'] or '—'}→{r['rating']}{chg} | {'通過' if r['ok'] else '未過：' + '；'.join(r['errors'])}{'｜注意：' + '；'.join(r['warnings']) if r['warnings'] else ''} |")
    out = "\n".join(L) + "\n"
    if A.report:
        open(A.report, "w", encoding="utf-8").write(out)
    print(out)
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
