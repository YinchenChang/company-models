#!/usr/bin/env python3
"""由 Wattonomics 快照摘錄 Oracle C0 對帳用的最小資料：
WIF_ 名稱中含 orcl 者，加上 In 頁 id 含 orcl 的列（不含園區列 cp_*）與共用參數 ai_sh、k_chip2it、tolband。
寫入 oracle/data/wattonomics_c0_<版本>.json（不進模型計算；Coord 頁只讀此檔）。
用法：python3 oracle/scripts/extract_wattonomics_c0.py [快照檔名]
  不給檔名＝讀 wattonomics/data/CURRENT_SNAPSHOT 指向的現行快照（v0.6.1 起；Coord F1「反向讀取」讀現行版）。
  python3 oracle/scripts/extract_wattonomics_c0.py wattonomics_snapshot_v0.3.2.json 重現舊檔 wattonomics_c0_v0.3.2.json（C0 對帳列與追公式仍讀它）。
"""
import json, os, sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
WD = os.path.join(ROOT, "wattonomics", "data")
fn = sys.argv[1] if len(sys.argv) > 1 else open(os.path.join(WD, "CURRENT_SNAPSHOT"), encoding="utf-8").read().strip()
S = json.load(open(os.path.join(WD, fn), encoding="utf-8"))
ver = S["source"]["version"]
names = {k: v for k, v in S["names"].items() if "orcl" in k}
keep = {"ai_sh", "k_chip2it", "tolband"}
rows = {}
for r in S["rows"]:
    i = r.get("id")
    if i and ((("orcl" in i) and not i.startswith("cp_")) or i in keep):
        rows[i] = {k: r.get(k) for k in ("label", "basis", "unit", "tag", "src", "note", "values")}
snap = "wattonomics/data/wattonomics_snapshot_v0.3.2.json（main，2026-11-14）" if ver == "v0.3.2" else f"wattonomics/data/{fn}"
out = {"source": {"file": S["source"]["file"], "version": ver, "sha256": S["source"]["sha256"],
                  "snapshot": snap,
                  "note": "Oracle C0 對帳用的最小摘錄（只讀 WIF_ 名稱值與 In 列；不進模型計算）；In 列 values 的第 0 欄＝In 頁 H 欄（2023），第 3 欄＝K 欄（2026）"},
       "names": names, "rows": rows}
dst = os.path.join(ROOT, "oracle", "data", f"wattonomics_c0_{ver}.json")
json.dump(out, open(dst, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(len(names), "names;", len(rows), "rows →", os.path.relpath(dst, ROOT))
