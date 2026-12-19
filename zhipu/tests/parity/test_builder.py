"""builder 結構性測試（不需 LibreOffice）：穩定 ID、yaml 與 Excel 一致、E6、OAI_Link 隔離、D4（本地化部署不進 Demand）。"""
import json
import re
import sys
from pathlib import Path

import openpyxl
import pytest
import yaml

REPO = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO / "builder"))
import build  # noqa: E402
from engine import Engine, current_model_path  # noqa: E402
sys.path.append(str(__import__("pathlib").Path(__file__).resolve().parents[3] / "tools" / "textdb"))
import rows_csv  # noqa: E402

EXPECT = yaml.safe_load((Path(__file__).parent / "scenarios.yaml").read_text(encoding="utf-8"))["workbook_expectations"]
SRC = rows_csv.load(REPO / "data" / "inputs" / "src.csv", sparse=("supersedes",))
INP = rows_csv.load(REPO / "data" / "inputs" / "inp.csv")
REG = json.loads((REPO / "builder" / "id_registry.json").read_text(encoding="utf-8"))


@pytest.fixture(scope="module")
def wb():
    return openpyxl.load_workbook(current_model_path())


def _same(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= 1e-12 * max(abs(a), abs(b), 1)
    return a == b


def test_src_ids_stable(wb):
    """SRC_ZP_nnn 由 Z1 發出：yaml、registry、Excel 三者一致，連號 001–604、不重用。"""
    assert [r["id"] for r in SRC] == [f"SRC_ZP_{i:03d}" for i in range(1, EXPECT["src_rows"] + 1)]
    assert REG["SRC"] == {r["key"]: r["id"] for r in SRC}
    ws = wb["SRC_ZP"]
    got = [(ws.cell(r, 1).value, ws.cell(r, 2).value) for r in range(5, 5 + len(SRC))]
    assert got == [(r["id"], r["key"]) for r in SRC]


def test_inp_ids_stable(wb):
    """INP_nnn 依鍵發號：registry 與 Excel 一致；退役號碼不在使用中；號碼不重複。"""
    ids = list(REG["INP"].values())
    assert len(set(ids)) == len(ids)
    assert not set(ids) & set(REG.get("retired_INP", []))
    assert set(REG["INP"]) == {r["key"] for r in INP}
    ws = wb["Inputs"]
    got = {ws.cell(r, 2).value: ws.cell(r, 1).value for r in range(5, 5 + len(INP))}
    assert got == REG["INP"]


def test_chk_ids_stable(wb):
    ids = list(REG["CHK"].values())
    assert len(set(ids)) == len(ids)
    assert not set(ids) & set(REG.get("retired_CHK", []))
    ws = wb["Checks"]
    got = {ws.cell(r, 2).value: ws.cell(r, 1).value for r in range(5, 5 + len(ids))}
    assert got == REG["CHK"]


def test_src_and_inputs_values_equal_yaml():
    """有數值的列：Excel 具名範圍的值＝yaml（Excel 優先：若 Excel 改過，需先回寫 yaml 或在報告說明）。"""
    eng = Engine(current_model_path())
    for r in SRC:
        for part, suf in (("value", ""), ("lo", "_Lo"), ("hi", "_Hi")):
            if isinstance(r[part], (int, float)):
                assert _same(eng.get_name(r["id"] + suf), r[part]), (r["id"], part)
    for r in INP:
        assert _same(eng.get_name(REG["INP"][r["key"]]), r["value"]), r["key"]


def test_inputs_tags_and_ranges():
    """共同規則第 4 節：Analogy／Assumed 一律給區間，且低 ≤ 值 ≤ 高；每列有依據與區間理由。"""
    for r in INP:
        assert r["tag"] in build.TAGS, r["key"]
        assert r.get("basis") and r.get("range"), r["key"]
        if r["tag"] in ("Analogy", "Assumed"):
            assert isinstance(r["lo"], (int, float)) and isinstance(r["hi"], (int, float)), r["key"]
        if all(isinstance(r[k], (int, float)) for k in ("lo", "value", "hi")):
            assert r["lo"] <= r["value"] <= r["hi"], r["key"]


def test_e6_no_constants_in_calc_sheets(wb):
    """E6：Demand、Revenue、Compute、Cost 的公式不得內含常數（恆等式 1−比例、1＋成長率除外；單位換算、天數、月數在 Inputs）。"""
    for s in build.CALC_SHEETS:
        if s in wb.sheetnames:
            assert build.e6_violations(wb[s]) == [], s
    n = sum(1 for s in ("Demand", "Revenue") for row in wb[s].iter_rows(min_row=5) for c in row
            if isinstance(c.value, str) and c.value.startswith("="))
    assert n >= 600


def test_oai_link_isolated(wb):
    """規格 D26：OAI_Link 只被 Checks（與 HTML）引用；其他頁公式不得含 OAI_ 或 OAI_Link!。"""
    assert build.oai_refs(wb) == []
    for ws in wb.worksheets:
        if ws.title in ("OAI_Link", "Checks"):
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    assert "OAI_Link!" not in c.value, f"{ws.title}!{c.coordinate}"


def test_onprem_not_in_demand(wb):
    """規格 D4：本地化部署（②③④）不耗智譜算力，不進 Demand。Demand 公式不得引用其 SRC 列或 REV_OnPrem／REV_Other。"""
    keys = [r["id"] for r in SRC if re.match(r"rev_(agent|gpllm|techsvc|onprem)_", r["key"])]
    for row in wb["Demand"].iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                assert not any(re.search(rf"\b{k}\b", c.value) for k in keys), c.coordinate
                assert "REV_OnPrem" not in c.value and "REV_Other" not in c.value, c.coordinate


def test_no_external_links_and_allowed_names(wb):
    """不使用 Excel 外部連結；計算頁引用的具名範圍只限 TK_／SRC_ZP_／INP_ 與本模型 DEM_／REV_ 名稱。"""
    names = set(wb.defined_names.keys())
    for s in ("Demand", "Revenue", "Compute", "Cost", "Funding", "Reverse"):
        for row in wb[s].iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    assert "[" not in c.value, c.coordinate
                    for tok in re.findall(r"\b[A-Za-z_][A-Za-z0-9_]*\b", c.value):
                        if tok in names:
                            assert tok.startswith(("TK_", "SRC_ZP_", "INP_", "DEM_", "REV_", "CMP_", "COST_", "FND_", "RVS_")), (s, c.coordinate, tok)


def test_z3_structure(wb):
    """Z3：Compute、Cost 存在且位於 Revenue 與 Checks 之間；Revenue 容量上限列引用 Compute（不再是 Inputs 佔位）；
    命題具名範圍與 OpenAI 同名；Compute／Cost 不引用 OAI_；Demand 不引用 Compute／Cost（無循環）。"""
    order = wb.sheetnames
    assert order.index("Revenue") < order.index("Compute") < order.index("Cost") < order.index("Checks")
    names = set(wb.defined_names.keys())
    for n in ("CMP_InfGW_Eff", "CMP_RDGW", "CMP_DemandGW", "CMP_SupplyGW", "CMP_InfAvailGW", "CMP_CapFactor", "CMP_Supply_VReq", "CMP_Eta",
              "COST_Compute", "COST_OnPremDelivery", "COST_NonCompExSBC", "COST_SBC", "COST_FullCash", "COST_PropRev_VR", "COST_PropFull_VR",
              "COST_PropGap_VR", "COST_PropGap_VR_Cloud", "COST_Coverage", "COST_CloudGM", "COST_PropGap_VR_USD"):
        assert n in names, n
    attr = wb.defined_names["REV_CapFactor"].attr_text
    ws = wb[attr.split("!")[0]]
    row = int(attr.split("$")[-1])
    for col in "DFGHI":
        assert ws[f"{col}{row}"].value.startswith("=Compute!"), col
    for row in wb["Demand"].iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                assert "Compute!" not in c.value and "Cost!" not in c.value, c.coordinate


def test_tk_table_rows_not_drivers(wb):
    """工作單 Z2 第 2 步：讀表列只供 Revenue 對照列與 Checks；Demand 不得引用 TK_Link。"""
    for row in wb["Demand"].iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                assert "TK_Link!" not in c.value and "TK_RD_" not in c.value, c.coordinate
    rows = {r: wb["Revenue"].cell(r, 2).value for r in range(7, wb["Revenue"].max_row + 1)}
    for r, lab in rows.items():
        for col in "DEFGHIKL":
            v = wb["Revenue"][f"{col}{r}"].value
            if isinstance(v, str) and "TK_Link!" in v:
                assert str(lab).startswith("TK："), (r, lab)


def test_z4_structure(wb):
    """Z4：Funding、Reverse 位於 Cost 與 Checks 之間；命題 2 與反向模式具名範圍與 OpenAI 同名。"""
    order = wb.sheetnames
    assert order.index("Cost") < order.index("Funding") < order.index("Reverse") < order.index("Checks")
    names = set(wb.defined_names.keys())
    for n in ("FND_FCF", "FND_Committed", "FND_ExtNeed", "FND_ExtNeedCum", "FND_CashEnd", "FND_Contingent", "FND_MinCash", "FND_CashNoExt",
              "FND_ExtNeedCumConv", "FND_FirstGapYear", "RVS_Target", "RVS_MultAPI", "RVS_MultSub", "RVS_MultProp", "RVS_ExtNeedCum",
              "RVS_MktImpliedRev", "RVS_EV", "RVS_PeerMult"):
        assert n in names, n


def test_reverse_not_fed_back(wb):
    """D22：反向模式只作對照，不回饋基準。Reverse 頁與 RVS_ 名稱只可被 Checks 引用；Reverse 只讀其他頁（不被讀）。"""
    for ws in wb.worksheets:
        if ws.title in ("Reverse", "Checks"):
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    assert "Reverse!" not in c.value and "RVS_" not in c.value, f"{ws.title}!{c.coordinate}"


def test_v015_coord_pl_not_fed_back():
    """v0.1.5 Coord（三層協調）、PL（標準損益表）只列示：其他頁的公式不得引用 Coord!、PL! 或 COORD_／PL_ 名稱。"""
    import re
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path())
    assert "Coord" in wb.sheetnames and "PL" in wb.sheetnames
    bad = []
    for ws in wb.worksheets:
        if ws.title in ("Coord", "PL"):
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and re.search(r"\bCoord!|\bPL!|\bCOORD_|\bPL_", c.value):
                    bad.append(f"{ws.title}!{c.coordinate}")
    assert not bad, bad[:10]


def test_tk_snapshot_baseline_equals_v22_6_xlsx():
    """v0.1.9：read_snapshot(source="snapshot-baseline")（Tokenomics 名稱快照 v22.6 基線）與 source="xlsx"（Tokenomics checkout 的 v22.6 活頁簿）
    讀出的 rows、讀表列（table）、hdr 逐字相同（數值相對誤差 1e-9）。需要 Tokenomics checkout（環境變數 TK_DIR，預設 /home/claude/tokenomics，且 model/CURRENT 為 v22.6）；找不到則略過。"""
    import os
    tk = Path(os.environ.get("TK_DIR", "/home/claude/tokenomics"))
    snap_dir = Path(os.environ.get("TK_SNAPSHOT_DIR", str(tk)))
    if not (tk / "model" / "CURRENT").exists() or not (snap_dir / "data" / "results" / "names_snapshot_v22_6.json").exists():
        pytest.skip("無 Tokenomics checkout")
    if "v22.6" not in (tk / "model" / "CURRENT").read_text(encoding="utf-8"):
        pytest.skip("Tokenomics checkout 的 model/CURRENT 不是 v22.6")
    from tk_link import read_snapshot
    b = read_snapshot(snap_dir, source="snapshot-baseline")
    x = read_snapshot(tk, source="xlsx")
    assert len(b["rows"]) == len(x["rows"]) == 77 and len(b["pending"]) == len(x["pending"]) and len(b["table"]) == len(x["table"]) == 7

    def same(ra, rb):
        d = {r["name"]: r for r in rb}
        for r in ra:
            o = d[r["name"]]
            for k in ("label", "unit", "kind", "status"):
                assert o[k] == r[k], (r["name"], k, o[k], r[k])
            assert len(o["values"]) == len(r["values"]), r["name"]
            for u, v in zip(o["values"], r["values"]):
                if isinstance(u, (int, float)) and isinstance(v, (int, float)):
                    assert abs(u - v) <= 1e-9 * max(abs(u), abs(v), 1e-300), (r["name"], u, v)
                else:
                    assert u == v, (r["name"], u, v)
    same(x["rows"], b["rows"])
    same(x["table"], b["table"])
    assert b["hdr_gen"] == x["hdr_gen"] and b["hdr_cost"] == x["hdr_cost"]


def test_tk_link_textdb_source_strings(wb):
    """v0.1.9：TK_Link B4＝textdb@<Tokenomics 提交前 7 碼>＝B5 前 7 碼（C 檢查同義）；讀 xlsx 來源才允許 v 開頭。"""
    ws = wb["TK_Link"]
    assert str(ws["B4"].value).startswith("textdb@"), ws["B4"].value
    assert ws["B4"].value[7:14] == str(ws["B5"].value)[:7]
