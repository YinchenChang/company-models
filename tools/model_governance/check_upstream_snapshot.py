#!/usr/bin/env python3
"""上游快照版本檢查（2026-12-04；Gemini G-A01 第 11、12 批 A01-vrt-01、A01-abb-01）。

Wattonomics 升版後，讀它快照的個股建置程式要同輪改讀新版並重建（專案規則：Wattonomics 升版後同輪重建下游）。
v0.3.7–v0.3.9 三次升版時 Vertiv、ABB 沒有跟著重建，成品停在 v0.3.6。本程式掃建置程式裡寫的
`wattonomics_snapshot_v<版>.json`，與 `wattonomics/data/CURRENT_SNAPSHOT` 比對：

  - 版本落後、且不在基準清單（upstream_snapshot_baseline.json）→ 失敗。
  - 基準清單列的是已知落後、待各線下次改版處理的檔案（只作對照、不進模型數值者為主）；
    清單內的檔案已跟上現行版時也失敗一次，提醒把它從清單刪掉（清單只減不增）。

用法：python3 tools/model_governance/check_upstream_snapshot.py [--list]
範圍：本專案（不含 software_ai/、physical_ai/、legacy*、docs/、wattonomics/ 本身，以及共用區 tools/、markets/）。只讀檔案文字，不需要 LibreOffice。

已知限制（2026-12-04 獨立核對指出）：
  - 只認 .py 裡寫出的字面檔名（wattonomics_snapshot_v*.json、wattonomics_c0_v*.json）；以變數組出檔名的程式抓不到。
  - 只查建置程式文字，不查 dist 成品是否已用新快照重建（那由 ai-semis-build 的重建比對把關）。
  - 只管 Wattonomics；Tokenomics、Siliconomics 快照未納入。
  - 「清單只減不增」靠審查，程式不強制。
"""
import glob
import json
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
BASE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "upstream_snapshot_baseline.json")
PAT = re.compile(r"wattonomics_(?:snapshot|c0)_(v[0-9.]+?)\.json")   # c0＝各公司由快照摘錄的 C0 對照檔，版號同快照
SKIP = ("software_ai/", "physical_ai/", "docs/", "wattonomics/", "tools/", "markets/")


def current():
    t = open(os.path.join(ROOT, "wattonomics", "data", "CURRENT_SNAPSHOT"), encoding="utf-8").read()
    m = PAT.search(t) or re.search(r"(v[0-9.]+[0-9])", t)
    return m.group(1)


def scan():
    out = {}
    for f in sorted(glob.glob(os.path.join(ROOT, "*", "**", "*.py"), recursive=True)):
        rel = os.path.relpath(f, ROOT).replace(os.sep, "/")
        if rel.startswith(SKIP) or "/legacy" in rel or "_待刪除" in rel:
            continue
        vs = sorted(set(PAT.findall(open(f, encoding="utf-8", errors="ignore").read())))
        if vs:
            out[rel] = vs
    return out


def main():
    cur = current()
    found = scan()
    base = json.load(open(BASE, encoding="utf-8"))["files"] if os.path.exists(BASE) else {}
    if "--list" in sys.argv:
        for f, vs in found.items():
            print(f"{f}\t{'、'.join(vs)}\t{'現行' if vs == [cur] else '落後'}")
        print(f"現行 Wattonomics 快照：{cur}")
        return 0
    bad, stale_base = [], []
    for f, vs in found.items():
        lag = [v for v in vs if v != cur]
        if lag and f not in base:
            bad.append((f, lag))
        if not lag and f in base:
            stale_base.append(f)
    for f in base:
        if f not in found:
            stale_base.append(f)
    for f, lag in bad:
        print(f"落後：{f} 讀 {'、'.join(lag)}，現行 {cur}（改讀現行版並重建，或經確認後列入基準清單）")
    for f in stale_base:
        print(f"基準清單過期：{f} 已不落後或已不存在，請從 upstream_snapshot_baseline.json 刪除")
    print(f"現行 Wattonomics 快照 {cur}；掃到 {len(found)} 個讀快照的建置程式；落後且不在清單 {len(bad)}；清單內 {len(base)}")
    return 1 if (bad or stale_base) else 0


if __name__ == "__main__":
    sys.exit(main())
