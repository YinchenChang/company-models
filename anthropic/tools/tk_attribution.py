#!/usr/bin/env python3
"""v0.2.6 TK 換來源歸因：一次只換一組 Tokenomics 名稱，以 LibreOffice 重算整本活頁簿，取主要輸出（不在 Python 另寫計算）。
比照 openai/tools/tk_attribution.py（v0.6.8）。

方法：以 --new 活頁簿為底，把 TK_Link 指定名稱組的值改回 --old 活頁簿的值，存成變體檔，LibreOffice 重算，從具名範圍讀輸出。
  OLD    全部組為舊值；NEW 全部組為新值；ONLY_g 只有 g 組為新值（其餘舊值）；LOO_g 只有 g 組為舊值（其餘新值）。
分組（--preset）：
  v026-ab  A→B：v21.10 → v22.6（牌價與牌價組合、全成本、L1 對照名稱與 B4_MixPaid）
  v026-bc  B→C：v22.6 → 文字資料庫現行值（研發占比與 N×k、全成本與訓練成本、L1_Ans3、其他）
注意：Val 的情境 A／C 營運快照為存檔值（data/val_scenarios.yaml），變體重算時不隨之更動；目標價欄以 B 情境活公式重算。
用法：python3 tools/tk_attribution.py --new <新>.xlsx --old <舊>.xlsx --preset v026-ab --out <json>
"""
import argparse
import json
import re
import sys
import tempfile
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "builder"))
from common import lo_recalc  # noqa: E402

OUTPUTS = {  # 名稱 → 說明（年度向量取 FY2025–2030 六格；純量取一格）；活頁簿沒有的名稱略過
    "REV_Gross": "營收（毛額）$B", "REV_Net": "營收（淨額）$B", "CMP_Eta": "η（各年）", "CMP_Eta2025": "η 2025",
    "CMP_SupplyGW": "供給 GW", "CMP_Supply_VReq": "供給 VR 等值 GW", "CMP_RDGW": "研發 GW", "CMP_InfGW_Eff": "有效推論 GW",
    "COST_Compute": "算力成本（合約實付＋自有）$B", "COST_RDCompute": "研發算力成本 $B", "COST_FullCash": "全成本（現金）$B",
    "COST_PropRev_VR": "每 VR 等值 GW 營收 $B", "COST_PropFull_VR": "每 VR 等值 GW 全成本 $B", "COST_PropGap_VR": "每 VR 等值 GW 差額 $B",
    "COST_Coverage": "營收覆蓋全成本比", "FND_FCF": "自由現金流 $B", "FND_ExtNeed": "外部資金需求（年）$B", "FND_ExtNeedCum": "累計外部資金需求 $B",
    "FND_CashNoExt": "無外部資金現金 $B", "FND_CashNoExtTrough": "無外部資金現金谷底 $B",
    "VAL_TP_DCF": "DCF 目標價", "VAL_TP_CompAdj": "調整後 Comparable 目標價", "VAL_TP_W": "加權目標價", "VAL_Up_W": "上檔空間", "VAL_Rating": "評等",
    "CHK_Errors": "Checks 錯誤數", "CHK_Warnings": "Checks 警示數",
}

PRESETS = {
    "v026-ab": {  # A→B：v21.10 → v22.6
        1: ("牌價與牌價組合（GPT-6.2 層級牌價）", [r"IF_Price.*", r"IF_FrontRef_.*", r"IF_RevGW_.*"]),
        2: ("全成本（IF_FullCost*）", [r"IF_FullCost.*"]),
        3: ("L1 對照名稱與 B4_MixPaid（只進對照列、Bridge、EtaDiag）", [r"L1_.*", r"B4_MixPaid"]),
    },
    "v026-bc": {  # B→C：v22.6 → 文字資料庫現行值
        1: ("研發占比與 N×k（IF_Alloc*）", [r"IF_Alloc.*", r"RNG_IF_Alloc.*"]),
        2: ("全成本與訓練成本", [r"IF_FullCost.*", r"IF_TrainCost.*"]),
        3: ("L1_Ans3", [r"L1_Ans3.*"]),
    },
}


def values(wb, name):
    t = wb.defined_names[name].attr_text
    sh, ref = t.rsplit("!", 1)
    ws = wb[sh.strip("'")]
    cells = ws[ref.replace("$", "")]
    if not isinstance(cells, tuple):
        return [cells.value]
    return [c.value for row in cells for c in (row if isinstance(row, tuple) else (row,))]


def tk_rows(ws):
    return {ws.cell(r, 1).value: r for r in range(10, ws.max_row + 1) if ws.cell(r, 1).value}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--new", type=Path, required=True)
    ap.add_argument("--old", type=Path, required=True)
    ap.add_argument("--out", type=Path, required=True)
    ap.add_argument("--preset", choices=tuple(PRESETS), required=True)
    a = ap.parse_args()
    new_ws = openpyxl.load_workbook(a.new, data_only=True)["TK_Link"]
    old_ws = openpyxl.load_workbook(a.old, data_only=True)["TK_Link"]
    nr, orr = tk_rows(new_ws), tk_rows(old_ws)
    diff = []
    for n, r in nr.items():
        if n in orr:
            nv = [new_ws.cell(r, c).value for c in range(10, 25)]
            ov = [old_ws.cell(orr[n], c).value for c in range(10, 25)]
            if nv != ov:
                diff.append(n)
    key = lambda n: (new_ws.cell(nr[n], 2).value if str(n).startswith(("NonNV!", "Inputs!")) else n)   # 讀表列以本模型名稱分組
    groups = {g: [n for n in diff if any(re.fullmatch(p_, key(n)) for p_ in pats)] for g, (_, pats) in PRESETS[a.preset].items()}
    used = sum(groups.values(), [])
    groups[max(groups) + 1] = [n for n in diff if n not in used]
    print({g: len(v) for g, v in groups.items()}, "異動名稱", len(diff), flush=True)
    outs = {k: v for k, v in OUTPUTS.items() if k in openpyxl.load_workbook(a.new, read_only=False).defined_names}

    def variant(old_groups, tag):
        wb = openpyxl.load_workbook(a.new)            # 公式版
        ws = wb["TK_Link"]
        for g in old_groups:
            for n in groups[g]:
                for c in range(10, 25):
                    ws.cell(nr[n], c).value = old_ws.cell(orr[n], c).value
        d = Path(tempfile.mkdtemp())
        f = d / f"{tag}.xlsx"
        wb.save(f)
        res = openpyxl.load_workbook(lo_recalc(f, d / "out"), data_only=True)
        return {k: values(res, k) for k in outs}

    gs = sorted(groups)
    scen = {"OLD": variant(gs, "OLD"), "NEW": variant([], "NEW")}
    for g in gs:
        scen[f"ONLY_{g}"] = variant([x for x in gs if x != g], f"ONLY_{g}")
        scen[f"LOO_{g}"] = variant([g], f"LOO_{g}")
        print("done", g, flush=True)
    a.out.write_text(json.dumps(dict(outputs=outs, groups=groups, group_names={g: PRESETS[a.preset].get(g, ("其他",))[0] for g in gs}, scen=scen),
                                ensure_ascii=False, indent=1, default=str), encoding="utf-8")


if __name__ == "__main__":
    main()
