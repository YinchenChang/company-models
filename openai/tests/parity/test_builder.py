"""builder 與 v0.5 遷移的結構性測試（不需 LibreOffice）。"""
import sys
from collections import Counter
from pathlib import Path

import pytest
import yaml

REPO = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO / "builder"))
from v05_map import build_map, load  # noqa: E402
from engine import Engine, current_model_path  # noqa: E402

EXPECT = yaml.safe_load((Path(__file__).parent / "scenarios.yaml").read_text(encoding="utf-8"))["workbook_expectations"]


@pytest.fixture(scope="module")
def R():
    return build_map()


def test_every_v05_leaf_has_a_destination(R):
    assert len(R.leaves) == EXPECT["v05_leaves"]
    assert [p for p in R.leaves if p not in R.dest] == []


def test_tagged_objects_count():
    n = 0

    def w(o):
        nonlocal n
        if isinstance(o, dict):
            n += "tag" in o
            [w(v) for v in o.values()]
        elif isinstance(o, list):
            [w(v) for v in o]
    w(load())
    assert n == EXPECT["v05_tagged_objects"]


def _same(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= 1e-12 * max(abs(a), abs(b), 1)       # LibreOffice 存檔保留 15 位有效數字
    return a == b


def test_src_and_inputs_values_equal_json(R):
    """SRC_OAI／Inputs 內每個有值的列，Excel 具名範圍的值必須等於 builder 由 v0.5 JSON 讀出的值。"""
    eng = Engine(current_model_path())
    for r in R.src_rows + R.inp_rows:
        if r["value"] != "":
            if isinstance(r["value"], str) and r["value"].startswith("="):      # v0.6.4 W4：公式值的列另測（test_w4_*）
                continue
            assert _same(eng.get_name(r["id"]), r["value"]), r["id"]


def test_classification_rules(R):
    for r in R.src_rows:
        assert not str(r["tag"]).startswith(("Assumed", "Analogy")), r["id"]
    kinds = Counter(k for k, _, _ in R.dest.values())
    assert kinds["SRC"] > 0 and kinds["INP"] > 0
    for p, (k, ref, why) in R.dest.items():
        if k == "TK":
            assert "TK_Link" in ref


def test_pending_list_resolved(R):
    """r3 E8 已逐項處理 v0.5 分類不明的 A 類項目；日後新增不明項目才會出現在 pending。"""
    assert isinstance(R.pending, list) and R.pending == []


def _e6_scan(ws):
    import re
    seen = 0
    for row in ws.iter_rows(min_row=5):
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                seen += 1
                f = re.sub(r"'?[A-Za-z_]+'?!\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?", "", c.value)    # 跨頁參照
                f = re.sub(r"\$?\b[A-Z]{1,3}\$?\d+\b", "", f)                          # 儲存格參照
                f = re.sub(r"\b[A-Za-z_][A-Za-z_0-9]*\b", "", f)                          # 具名範圍與函數
                f = f.replace("(1-", "(").replace("+1)", ")").replace("(1+", "(")   # 恆等式：1−比例；年數含頭尾的 +1；1＋成長率（P2）
                assert not re.search(r"\d", f), f"{ws.title}!{c.coordinate} 公式含常數：{c.value}"
    return seen


def test_e6_no_constants_in_v9_formulas():
    """E6：Derived_V9 的公式不得內含常數（算式中的『1-比例』恆等式除外）；換算係數與比例必須在 Inputs。"""
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path())
    assert _e6_scan(wb["Derived_V9"]) >= 9


def test_e6_no_constants_in_p2_formulas():
    """E6（P2）：Demand、Revenue 兩頁的公式不得內含常數；恆等式只容許 1−比例、1＋成長率；定義常數（天數、月數、單位換算）在 Inputs。"""
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path())
    assert _e6_scan(wb["Demand"]) >= 200
    assert _e6_scan(wb["Revenue"]) >= 200


def test_v12_pro_constraints_in_src(R):
    """V12：SRC_OAI 只登 pro 的兩個約束（倍數、占比上限），不再登 pro 的用戶人數點值。"""
    pro = [r for r in R.src_rows if r["metric"].startswith("Pro ")]
    assert len(pro) == 2
    assert {r["unit"] for r in pro} == {"倍", "比例"}


def test_e6_no_constants_in_p3_formulas():
    """E6（P3）：Compute 頁的公式不得內含常數；恆等式只容許 1−比例、年數 +1、1＋成長率；定義常數（T→M、等差級數除數）在 Inputs。
    世代名稱與成本情境為文字格（SUMIFS 的鍵），不在公式內。"""
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path())
    assert _e6_scan(wb["Compute"]) >= 600


def test_e6_no_constants_in_p4_formulas():
    """E6（P4）：Cost 頁的公式不得內含常數；恆等式只容許 1−比例、年數 +1、1＋成長率；定義常數（$M→$B、$→$B、等差級數除數）在 Inputs。
    世代名稱與成本情境為文字格（SUMIFS 的鍵），不在公式內。"""
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path())
    assert _e6_scan(wb["Cost"]) >= 500
    assert _e6_scan(wb["Compute"]) >= 620


def test_e6_no_constants_in_p5_formulas():
    """E6（P5）：Funding、Reverse 兩頁的公式不得內含常數；恆等式只容許 1−比例、年數 +1、1＋成長率；定義常數（$M→$B、月數）在 Inputs。"""
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path())
    assert _e6_scan(wb["Funding"]) >= 150
    assert _e6_scan(wb["Reverse"]) >= 180


def test_reverse_not_fed_back():
    """R1／共同規則第 4 節：反向模式只作對照區塊——除 Checks 外，沒有任何頁的公式引用 Reverse 頁或 RVS_ 具名範圍。"""
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path())
    for ws in wb.worksheets:
        if ws.title in ("Reverse", "Checks"):
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    assert "Reverse!" not in c.value and "RVS_" not in c.value, f"{ws.title}!{c.coordinate} 引用反向模式：{c.value}"


def test_e6_no_constants_in_pxq_formulas():
    """E6（v0.6.1）：PxQ 頁的公式不得內含常數；恆等式只容許 1−比例、年數 +1。文字格式字串（TEXT 的 "0.0"）與引號內文字不計。"""
    import re
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path())
    ws = wb["PxQ"]
    seen = 0
    for row in ws.iter_rows(min_row=6):
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                seen += 1
                f = re.sub(r'"[^"]*"', "", c.value)
                f = re.sub(r"'?[A-Za-z_]+'?!\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?", "", f)
                f = re.sub(r"\$?\b[A-Z]{1,3}\$?\d+\b", "", f)
                f = re.sub(r"\b[A-Za-z_][A-Za-z_0-9]*\b", "", f)
                f = f.replace("(1-", "(").replace("+1)", ")").replace("-1,", ",").replace("-1)", ")")
                f = re.sub(r"\+1$", "", f)                               # 年數含頭尾的 +1（年度序位）
                assert not re.search(r"\d", f), f"PxQ!{c.coordinate} 公式含常數：{c.value}"
    assert seen >= 700


def test_pxq_reference_whitelist():
    """v0.6.2：PxQ 頁公式只許引用 TK_（且須在 P×Q 取數名稱清單內，或表頭 TK_HdrGen／TK_HdrCost）、INP_、SRC_OAI_、CMP_、REV_ 與本頁名稱（PXQ_）；不得引用 B4_／AL_／L1_／CTL_，也不得直接引用其他頁儲存格。"""
    import re
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path())
    ws = wb["PxQ"]
    import sys
    sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "builder"))
    from tk_link import PXQ_NAMES
    tk_ok = {"TK_" + n for n in PXQ_NAMES} | {"TK_HdrGen", "TK_HdrCost"}
    allowed = ("TK_", "INP_", "SRC_OAI_", "CMP_", "REV_", "PXQ_")
    funcs = {"SUM", "SUMPRODUCT", "SUMIFS", "SUMSQ", "INDEX", "LN", "AVERAGE", "IF", "ABS", "TEXT", "COUNTIF"}
    for row in ws.iter_rows(min_row=6):
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                f = re.sub(r'"[^"]*"', "", c.value)
                assert "!" not in f, f"PxQ!{c.coordinate} 直接引用其他頁：{c.value}"
                for tok in re.findall(r"\b[A-Za-z_][A-Za-z_0-9]*\b", f):
                    if tok in funcs or re.fullmatch(r"[A-Z]{1,3}\d+", tok) or re.fullmatch(r"[A-Z]{1,3}", tok):
                        continue
                    assert tok.startswith(allowed), f"PxQ!{c.coordinate} 引用不在白名單：{tok}（{c.value}）"
                    if tok.startswith("TK_"):
                        assert tok in tk_ok, f"PxQ!{c.coordinate} 引用 TK_ 名稱不在 P×Q 取數清單：{tok}"
                    assert not tok.startswith(("TK_B4_", "TK_AL_", "TK_L1_", "TK_CTL_")), tok


def test_pxq_not_fed_back():
    """PxQ 是下游對照頁：除 Checks 外，沒有任何頁的公式引用 PxQ 或 PXQ_ 名稱。"""
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path())
    for ws in wb.worksheets:
        if ws.title in ("PxQ", "Checks"):
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    assert "PxQ!" not in c.value and "PXQ_" not in c.value, f"{ws.title}!{c.coordinate}"


def test_tk_link_single_snapshot_textdb():
    """v0.6.8 起 TK_Link 讀 Tokenomics 文字資料庫名稱快照（B4＝textdb@<提交>）；v0.6.4：TK_Link 為單一 Tokenomics v21.7 快照（v0.6.2 起單一快照；v0.6.3 換版 v19.0→v21.4；v0.6.4 換版 v21.4→v21.7，88 名數值逐名不變）（88 名有值、待提供 2 名）；TK_PxQ 頁與 TKQ_ 名稱已退役；前 63 名列位與 v0.6.1 相同（名稱、列序不變）。"""
    import openpyxl
    root = Path(__file__).resolve().parents[2]
    old = openpyxl.load_workbook(root / "model" / "archive" / "20261022_OpenAI_v0.6.1.xlsx", data_only=True)["TK_Link"]
    new = openpyxl.load_workbook(current_model_path(), data_only=True)
    assert "TK_PxQ" not in new.sheetnames
    assert not any(n.startswith("TKQ_") for n in new.defined_names)
    cur = new["TK_Link"]
    assert str(cur["B4"].value).startswith("textdb@"), cur["B4"].value
    n = 0
    for r in range(10, 200):
        if old.cell(r, 1).value is None:
            continue
        n += 1
        assert old.cell(r, 1).value == cur.cell(r, 1).value, r          # 名稱、列序不變
        assert old.cell(r, 2).value == cur.cell(r, 2).value, r
    assert n == 63
    ok = sum(1 for r in range(10, 200) if cur.cell(r, 6).value == "OK")
    assert ok == 88
    for r in range(10, 200):
        v = cur.cell(r, 1).value
        assert not (v and str(v).startswith(("B4_", "AL_", "CTL_")))
        assert not (v and str(v).startswith("L1_") and not str(v).startswith("L1_Ans3"))   # L1_ 只許 L1_Ans3（Q3 對照；下游契約第 15 條）


def _pxq_values():
    """以 LibreOffice 重算後的值讀 PxQ（建置時已重算並存檔；此處讀模型檔內的快取值）。"""
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path(), data_only=True)
    return wb["PxQ"]


def test_pxq_three_scope_structure():
    """v0.6.3：PxQ 頂部主輸出＝三口徑 × 低／基準／高；2025 對照；倍數與持平門檻表齊備；欄 D–N 共 11 欄案例。"""
    ws = _pxq_values()
    hdr = [ws.cell(5, c).value for c in range(4, 15)]
    assert hdr[:2] == ["2025 指數內插", "2025 線性內插"]
    assert [h for h in hdr[2:]] == [f"口徑{z} {lv}" for z in "一二三" for lv in ("低", "基準", "高")]
    base = {1: (9, 2.26, 26.3), 2: (10, 3.0, 35.0), 3: (11, 4.6, 50.0)}      # v0.6.4 W1：口徑一基準 GW 2.34→2.26
    for s, (r, gw, rev) in base.items():
        assert abs(ws.cell(r, 8).value - gw) < 1e-9 and abs(ws.cell(r, 10).value - rev) < 1e-9
    r25 = ws["F12"].value
    assert abs(r25 - 1.239) < 0.001
    for s, mult in ((1, 0.959), (2, 0.96), (3, 0.90)):
        assert abs(ws.cell(14 + s, 5).value - mult) < 0.01 * mult + 0.005, (s, ws.cell(14 + s, 5).value)
    # 持平門檻（A 段表）
    expect = {21: (2.4014, 2.1669, 1.9218), 22: (3.1958, 2.8837, 2.5575), 23: (4.5654, 4.1196, 3.6536)}
    for r, vals in expect.items():
        for c, v in zip((4, 5, 6), vals):
            assert abs(ws.cell(r, c).value / v - 1) < 0.01, (r, c)


def test_w3_gw_route_token_ledger():
    """W3：GW 路線 token 帳 (A) 交接檔組合×0.85 ＝2.10；(B) ×0.806 ＝1.99；容差 1%。"""
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path(), data_only=True)
    ws = wb["PxQ"]
    names = {n: wb.defined_names[n].attr_text for n in ("PXQ_TokLedger", "PXQ_TokLedgerRel")}
    sheet, rng = names["PXQ_TokLedger"].split("!")
    cells = [c.value for c in ws[rng.replace("$", "")][0]]
    # v0.6.8（Project 決定 b）：對照值為 Tokenomics v21.7 時代證據檔；TK 自 v22.6 起 Q 面上升約 4.4%，差異來自 TK 版本，容差放寬到 6%，Checks C166／C167 為 OK 或 WARN（不是 ERR）
    assert abs(cells[0] / 2.10 - 1) <= 0.06 and abs(cells[1] / 1.99 - 1) <= 0.06, cells       # 第二條：對舊證據值不超過 6%
    for g, e in zip(cells, (2.1918, 2.0731, 1.9543)):                                          # 第一條：鎖回新 TK 值（v0.6.8；v0.6.7 為 2.0966／1.9876／1.8703）
        assert abs(g / e - 1) <= 0.001, (cells, e)
    ck = wb["Checks"]
    st = {ck.cell(r, 1).value: ck.cell(r, 5).value for r in range(5, 250)}
    assert st["C166"] in ("OK", "WARN") and st["C167"] in ("OK", "WARN"), st


def test_fairwater_six_scenarios_match_j7():
    """J7：六組 Q2 GW（占比 × 日期）的倍數與證據檔一致（容差 1%），範圍 0.76–0.98。"""
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path(), data_only=True)
    sheet, rng = wb.defined_names["PXQ_FW_Mult"].attr_text.split("!")
    got = [r[0].value for r in wb["PxQ"][rng.replace("$", "")]]
    exp = [0.98249, 0.90648, 0.92599, 0.83742, 0.85707, 0.76092]
    assert len(got) == 6
    for g, e in zip(got, exp):
        assert abs(g / e - 1) <= 0.01, (g, e)
    assert abs(min(got) - 0.76) < 0.01 and abs(max(got) - 0.98) < 0.01


def test_pxq_recon_6b_clean():
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path(), data_only=True)
    sheet, rng = wb.defined_names["PXQ_ReconBad"].attr_text.split("!")
    assert wb["PxQ"][rng.replace("$", "")].value == 0


def test_w1_scope1_gw_values():
    """v0.6.4 W1：口徑一 Q2 季平均 GW 基準／低／高＝2.26／2.17／2.35（INP_289–291）；J7 列 INP_297 不改（2.34）。"""
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path(), data_only=True)
    ws = wb["Inputs"]
    got = {ws.cell(r, 1).value: [ws.cell(r, c).value for c in (5, 6, 7)] for r in range(5, ws.max_row + 1)}
    assert got["INP_289"] == [2.26, 2.17, 2.35]
    assert got["INP_290"] == [2.17, 2.17, 2.17] and got["INP_291"] == [2.35, 2.35, 2.35]
    assert got["INP_297"][0] == 2.34
    px = wb["PxQ"]
    for c, exp in zip((4, 5, 6), (0.999, 0.959, 0.921)):          # B 段 README：倍數 0.999／0.959／0.921
        assert abs(px.cell(15, c).value - exp) < 0.01 * exp, (c, px.cell(15, c).value)


def test_w2_d2_derivation_matches_b_segment():
    """v0.6.4 W2：第 8.4 節（A 證據重現）對 B 段 token帳：第 5 列 3.531／5.071／6.610、第 6 列 7.606、token 帳 k＝1 為 1.857／1.769／1.689，k＝2 為 1.666／1.530／1.414（容差 1%）；對帳項數 0；基準 token 帳 (A)(B) 不變。"""
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path(), data_only=True)
    ws = wb["PxQ"]
    rows = {str(ws.cell(r, 2).value).split(" ")[0]: r for r in range(290, ws.max_row + 1) if ws.cell(r, 1).value and str(ws.cell(r, 2).value)[:2] in ("1.", "2a", "2b", "3.", "4.", "5.", "5′", "6.", "7a", "7b", "7c", "7d")}
    def vals(key):
        return [ws.cell(rows[key], c).value for c in (4, 5, 6)]
    for key, exp in (("5.", (3.531, 5.071, 6.610)), ("5′.", (7.063, 10.141, 13.220)), ("7a.", (1.857, 1.769, 1.689)), ("7b.", (1.666, 1.530, 1.414)), ("3.", (0.3503, 0.5030, 0.6558))):
        for g, e in zip(vals(key), exp):
            if key == "7a.":      # v0.6.8：token 帳（7a／7b）隨 TK Q 面（v22.6 起約 +4.4%）改變：先鎖新值（0.1%），再對舊證據值不超過 6%
                e2 = {"7a.": (1.9412, 1.8491, 1.7653)}[key][list(vals(key)).index(g)]
                assert abs(g / e2 - 1) <= 0.001, (key, g, e2)
            if key == "7b.":
                e2 = (1.7421, 1.5990, 1.4777)[list(vals(key)).index(g)]
                assert abs(g / e2 - 1) <= 0.001, (key, g, e2)
            assert abs(g / e - 1) <= (0.06 if key in ("7a.", "7b.") else 0.01), (key, g, e)
    assert abs(vals("6.")[1] / 7.606 - 1) <= 0.01
    sheet, rng = wb.defined_names["PXQ_D2ReconBad"].attr_text.split("!")
    assert ws[rng.replace("$", "")].value in (0, 2)      # v0.6.8：C178 為 WARN 等級；v22.6 起 2 項超出 1% 容差（TK 版本差），不得更多
    led = [c.value for c in ws[wb.defined_names["PXQ_TokLedger"].attr_text.split("!")[1].replace("$", "")][0]]
    assert abs(led[0] / 2.0966 - 1) < 0.06 and abs(led[1] / 1.9876 - 1) < 0.06      # 對舊證據值不超過 6%
    assert abs(led[2] / (1.9365 * 2.26 / 2.34) - 1) < 0.06
    for g, e in zip(led, (2.1918, 2.0731, 1.9543)):                                  # 鎖回新 TK 值
        assert abs(g / e - 1) < 0.001, (led, e)       # (C) 原為 v0.6.3 值 × 2.26 ÷ 2.34


def test_w4_derived_revenue_inputs():
    """v0.6.4 W4：SRC_OAI_141–143 退役並移入 Inputs（公式）；基準值與 v0.6.3 相同（26.8／26.3／35）；SRC_OAI_144、145 不動。"""
    import json
    import openpyxl
    root = Path(__file__).resolve().parents[2]
    reg = json.loads((root / "builder" / "id_registry.json").read_text(encoding="utf-8"))
    assert {"SRC_OAI_141", "SRC_OAI_142", "SRC_OAI_143"} <= set(reg["retired"]["SRC"])
    wf = openpyxl.load_workbook(current_model_path())
    wv = openpyxl.load_workbook(current_model_path(), data_only=True)
    assert not any(n in wf.defined_names for n in ("SRC_OAI_141", "SRC_OAI_142", "SRC_OAI_143"))
    assert "SRC_OAI_144" in wf.defined_names and "SRC_OAI_145" in wf.defined_names
    want = {"營收：2026 Q2 年化（含廣告；對照）": 26.8, "營收：2026 Q2 年化（不含廣告）": 26.3, "營收：FY2026 預測（不含廣告）": 35.0}
    seen = 0
    for r in range(5, wf["Inputs"].max_row + 1):
        nme = wf["Inputs"].cell(r, 2).value
        if nme in want:
            seen += 1
            assert str(wf["Inputs"].cell(r, 5).value).startswith("="), nme
            assert abs(wv["Inputs"].cell(r, 5).value - want[nme]) < 1e-9, nme
    assert seen == 3
    for r in range(5, wf["SRC_OAI"].max_row + 1):
        assert wf["SRC_OAI"].cell(r, 1).value not in ("SRC_OAI_141", "SRC_OAI_142", "SRC_OAI_143")


def test_v065_coord_not_fed_back():
    """v0.6.5 Coord（三層協調）只列示：除本頁與 Checks 外，任何公式不得引用 Coord! 或 COORD_ 名稱。"""
    import re
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path())
    assert "Coord" in wb.sheetnames
    bad = []
    for ws in wb.worksheets:
        if ws.title in ("Coord", "Checks"):
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and re.search(r"\bCoord!|\bCOORD_", c.value):
                    bad.append(f"{ws.title}!{c.coordinate}")
    assert not bad, bad[:10]


def test_v067_actuals_rows_not_fed_back():
    """v0.6.7：Revenue 第九節 R53–R61（2026 Q3 實績與 11 月底年化營收對照）只列示：
    除本節自己與 Checks 外，任何公式不得引用這幾列（同頁直接引用、跨頁 Revenue! 引用、REV_Act_ 具名範圍）；SRC_OAI_149–160、INP_321 也只被本節與 Checks 引用。"""
    import re
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path())
    rev = wb["Revenue"]
    codes = {f"R{n}": None for n in range(53, 62)}
    for r in range(1, rev.max_row + 1):
        if rev.cell(r, 1).value in codes:
            codes[rev.cell(r, 1).value] = r
    assert all(codes.values()), codes
    lo, hi = min(codes.values()), max(codes.values())
    names = [n for n in wb.defined_names if n.startswith("REV_Act_")]
    assert len(names) == 9, names
    only_here = re.compile(r"\bSRC_OAI_(149|15\d|160)\b|\bINP_321\b")       # a–l 與 W2；R53–R61 與 Checks 才可引用，另 R57–R60 對 SRC 單值引用屬本節
    bad = []
    for ws in wb.worksheets:
        if ws.title == "Checks":
            continue
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not (isinstance(v, str) and v.startswith("=")):
                    continue
                in_section = ws.title == "Revenue" and lo <= c.row <= hi
                if in_section:
                    continue
                if any(n in v for n in names):
                    bad.append(f"{ws.title}!{c.coordinate}（REV_Act_）")
                if only_here.search(v):
                    bad.append(f"{ws.title}!{c.coordinate}（SRC_OAI_149–160／INP_321）")
                if ws.title != "Revenue" and re.search(r"Revenue!\$?[A-Z]{1,2}\$?(%s)\b" % "|".join(str(r) for r in range(lo, hi + 1)), v):
                    bad.append(f"{ws.title}!{c.coordinate}（Revenue! 第九節列）")
                if ws.title == "Revenue" and re.search(r"(?<![A-Za-z!])\$?[D-I]\$?(%s)\b" % "|".join(str(r) for r in range(lo, hi + 1)), v):
                    bad.append(f"{ws.title}!{c.coordinate}（Revenue 同頁第九節列）")
    assert not bad, bad[:10]


def test_v067_actuals_values_and_inputs_unchanged():
    """v0.6.7：R53–R61 的基準／低／高與工作單預期值一致（容差 1e-3）；既有 R27（2026）仍為 34.20。"""
    import openpyxl
    wb = openpyxl.load_workbook(current_model_path(), data_only=True)
    rev = wb["Revenue"]
    row = {rev.cell(r, 1).value: r for r in range(1, rev.max_row + 1) if rev.cell(r, 1).value}
    exp = {"R53": (4.1667, 4.0833, 4.2500), "R54": (4.0453, 3.9644, 4.1262), "R55": (4.2917, 4.0833, 4.5050), "R56": (12.5036, 12.1311, 12.8812),
           "R57": (34.9036, 34.4311, 35.3312), "R58": (-0.6999, None, None), "R59": (1.0964, None, None), "R60": (0.1305, None, None), "R61": (1.0959, None, None)}
    for k, vals in exp.items():
        for col, e in zip("EFG", vals):
            v = rev[f"{col}{row[k]}"].value
            if e is None:
                assert v is None, (k, col, v)
            else:
                assert abs(v - e) < 1e-3, (k, col, v, e)
    assert abs(rev[f"E{row['R27']}"].value - 34.2) < 0.005



def test_tk_snapshot_baseline_equals_v22_6_xlsx():
    """v0.6.8：read_snapshot(source="snapshot-baseline")（Tokenomics 名稱快照 v22.6 基線）與 source="xlsx"（Tokenomics checkout 的 v22.6 活頁簿）
    讀出的 rows、hdr 逐字相同（數值相對誤差 1e-9）。需要 Tokenomics checkout（環境變數 TK_DIR，預設 /home/claude/tokenomics，且 model/CURRENT 為 v22.6）；找不到則略過。"""
    import os
    import sys
    import pytest
    tk = Path(os.environ.get("TK_DIR", "/home/claude/tokenomics"))
    snap_dir = Path(os.environ.get("TK_SNAPSHOT_DIR", str(tk)))     # 快照檔所在 checkout（預設同 tk）；可指向只含已提交快照檔的目錄
    if not (tk / "model" / "CURRENT").exists() or not (snap_dir / "data" / "results" / "names_snapshot_v22_6.json").exists():
        pytest.skip("無 Tokenomics checkout")
    if "v22.6" not in (tk / "model" / "CURRENT").read_text(encoding="utf-8"):
        pytest.skip("Tokenomics checkout 的 model/CURRENT 不是 v22.6")
    sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "builder"))
    from tk_link import read_snapshot
    b = read_snapshot(snap_dir, source="snapshot-baseline")
    x = read_snapshot(tk, source="xlsx")
    assert len(b["rows"]) == len(x["rows"]) == 88 and len(b["pending"]) == len(x["pending"])
    rb = {r["name"]: r for r in b["rows"]}
    for r in x["rows"]:
        o = rb[r["name"]]
        for k in ("label", "unit", "kind", "status"):
            assert o[k] == r[k], (r["name"], k, o[k], r[k])
        assert len(o["values"]) == len(r["values"]), r["name"]
        for u, v in zip(o["values"], r["values"]):
            if isinstance(u, (int, float)) and isinstance(v, (int, float)):
                assert abs(u - v) <= 1e-9 * max(abs(u), abs(v), 1e-300), (r["name"], u, v)
            else:
                assert u == v, (r["name"], u, v)
    assert b["hdr_gen"] == x["hdr_gen"] and b["hdr_cost"] == x["hdr_cost"]
