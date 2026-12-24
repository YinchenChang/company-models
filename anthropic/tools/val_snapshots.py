#!/usr/bin/env python3
"""Val 情境 A／C 快照（工作單 20261111 F7）：改 Inputs → LibreOffice 重算 → 讀 Val 第 3 節「情境 B」來源列（活公式）→ 寫 data/val_scenarios.yaml。

情境（v0.3.0 起）：
- A：營收估計取高情境（re_sw_hi＝1；RevEst 三種方法各取高端後的中位數，算力占營收下限取 45%）。
- B：基準（快照只供過期檢查）。
- C：營收估計取低情境（re_sw_lo＝1；算力占營收下限取 60%）。
v0.2.6 以前：A、C 取 api_gn_2027–2030 的高、低端（C 另設 2026Q4＝Q3）。
用法：python3 tools/val_snapshots.py model/<現行>.xlsx
"""
from __future__ import annotations

import datetime as dt
import sys
from pathlib import Path

import openpyxl
import yaml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from val_recalc import ROOT, run_many  # noqa: E402

sys.path.insert(0, str(ROOT / "builder"))
from a11 import SRC_ZH, SRCK  # noqa: E402

SCN = {
    "A": dict(desc="營收估計取高情境（2027 年 1,460 億、2028 年 2,530 億美元；算力占營收下限 45%）", ov={"re_sw_hi": 1}),
    "B": dict(desc="基準", ov={}),
    "C": dict(desc="營收估計取低情境（2027 年 833 億、2028 年 963 億美元；算力占營收下限 60%）", ov={"re_sw_lo": 1}),
}


def reader(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Val"]
    lab = {ws.cell(r, 1).value: r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value}
    vals = {}
    for k in SRCK:
        r = lab[f"{SRC_ZH[k]}（B）"]
        vals[k] = [float(ws.cell(r, c).value) for c in range(3, 8)]
    extra = {n: wb.defined_names[n] for n in ("REV_D2Ratio",)}
    sh, ref = extra["REV_D2Ratio"].attr_text.split("!")
    d2 = wb[sh][ref.replace("$", "")].value
    return dict(values=vals, d2=d2)


def main():
    model = Path(sys.argv[1]).resolve()
    res = run_many(model, {s: v["ov"] for s, v in SCN.items()}, reader, workers=3)
    out = dict(note="tools/val_snapshots.py 產生；值＝LibreOffice 重算後的 Val 第 3 節 B 列（各情境改 Inputs 後）；勿手改",
               model=model.name, date=dt.date.today().isoformat(), scenarios={})
    for s, v in SCN.items():
        out["scenarios"][s] = dict(id=f"VAL_SCN_{s}", desc=v["desc"], overrides={k: str(x) for k, x in v["ov"].items()}, model=model.name,
                                   d2_ratio=res[s]["d2"], values=res[s]["values"])
    p = ROOT / "data" / "val_scenarios.yaml"
    p.write_text(yaml.safe_dump(out, allow_unicode=True, sort_keys=False, width=200), encoding="utf-8")
    for s in SCN:
        print(s, "D2", round(res[s]["d2"], 4), {k: [round(x, 3) for x in v] for k, v in res[s]["values"].items()})


if __name__ == "__main__":
    main()
