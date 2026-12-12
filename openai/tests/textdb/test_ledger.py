"""OpenAI 每 GW 產出帳 v0.1 的檢查。

1. 用途占比、等級占比相加為 1。
2. Analogy／Assumed 都有區間；唯一例外是來源沒有區間、note 寫明「區間待補」的參考任務長度（task_isl、task_osl），
   清單固定，新增例外會失敗。
3. 結果可由 Tokenomics 計算器重算（找不到計算器時 pytest.importorskip 跳過）。
4. 不依賴計算器的獨立重算：用 tools/textdb_ledger_lib.independent() 逐項重算，與結果表比對。
5. 機隊站點平均可由 Tokenomics 的 Epoch 時間表重現（找不到 Tokenomics clone 時跳過），且合計與 P0-E 表二一致。
"""
import csv
import math
import os
import sys

import pytest

HERE = os.path.dirname(os.path.abspath(__file__))
OPENAI = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(OPENAI, "tools"))
import textdb_ledger_lib as L  # noqa: E402

Y = "y2026"
CASES = ["low", "base", "high"]
RANGE_PENDING = {"task_isl", "task_osl"}
PLACEHOLDER = {"tok_gw_year"}  # chip=other 的佔位格（tag 為過渡值「待證據」）


def close(a, b, rel=1e-9):
    return math.isclose(a, b, rel_tol=rel, abs_tol=1e-9)


def test_use_share_sums_to_one():
    T = L.inputs_table()
    s = sum(float(r["value"]) for r in T["use_share"].values())
    assert close(s, 1.0)
    R = L.results()
    assert L.get(R, "use_share_ok", year=Y) == "TRUE"


def test_level_mix_sums_to_one():
    T = L.inputs_table()
    assert close(sum(float(r["value"]) for r in T["level_mix"].values()), 1.0)
    assert L.get(L.results(), "level_mix_ok") == "TRUE"


def test_chip_frac_sums_to_one_per_site():
    T = L.inputs_table()
    for site, _ in L.dims()["site"]:
        s = sum(float(r["value"]) for k, r in T["chip_frac"].items() if dict(k)["site"] == site)
        assert close(s, 1.0), site


def test_analogy_assumed_have_ranges():
    bad, pending = [], []
    for r in L.input_rows():
        if r["tag"] in ("Analogy", "Assumed"):
            has = (r["low"] or "").strip() and (r["high"] or "").strip()
            if not has:
                if r["name"] in RANGE_PENDING and "區間待補" in r["note_zh"]:
                    pending.append(r["name"])
                else:
                    bad.append((r["file"], r["name"], r["dims"]))
            else:
                assert float(r["low"]) <= float(r["value"]) <= float(r["high"]), (r["name"], r["dims"])
    assert not bad, bad
    assert len(pending) == 8  # task_isl、task_osl 各 4 級


def test_every_input_tagged_except_placeholders():
    for r in L.input_rows():
        assert r["tag"], r
        if r["tag"] == "待證據":
            assert r["name"] in PLACEHOLDER and r["dims"].get("chip") == "other", r


def test_no_forbidden_words_in_report():
    for p in [os.path.join(OPENAI, "docs", "reports", "20261212_每GW產出帳_v0.1.html"),
              os.path.join(OPENAI, "docs", "reports", "20261212_每GW產出帳_v0.1.md")]:
        if os.path.exists(p):
            txt = open(p, encoding="utf-8").read()
            assert "換算係數" not in txt and "反推係數" not in txt


def test_independent_recalc_matches_results():
    R = L.results()
    for c in CASES:
        x = L.independent(c)
        assert close(L.get(R, "gw_total", year=Y, case=c), x["gw_total"])
        for chip, v in x["gw"].items():
            assert close(L.get(R, "gw", chip=chip, year=Y, case=c), v), chip
        assert close(L.get(R, "untracked_it_mw", case=c), x["untracked_mw"])
        for u in x["actual"]:
            assert close(L.get(R, "ideal_tok_total", use=u, year=Y, case=c), x["ideal"][u]), u
            assert close(L.get(R, "theory_tok_total", use=u, year=Y, case=c), x["theory"][u]), u
            assert close(L.get(R, "actual_tok_total", use=u, year=Y, case=c), x["actual"][u]), u
        assert close(L.get(R, "revenue_list_basis", year=Y, case=c), x["revenue"])
        assert close(L.get(R, "ratio_rev_axios", year=Y, case=c), x["ratio_axios"])
        assert close(L.get(R, "ratio_rev_wsj", year=Y, case=c), x["ratio_wsj"])
        assert close(L.get(R, "ratio_api_floor_to_paid", year=Y, case=c), x["ratio_api"])
    for lv, p in L.independent("base")["unit_price"].items():
        assert close(L.get(R, "unit_price", level=lv), p)
    for k, v in R["ideal_tok"].items():
        if dict(k)["chip"] == "other":
            assert v == "缺產出模型"


def test_fleet_totals_match_p0e_table2():
    # P0-E 表二：2026 平均 站點 1.01／1.41／2.06，合計 2.40／2.58／2.83（兩位小數）
    want_sites = {"low": 1.01, "base": 1.41, "high": 2.06}
    want_total = {"low": 2.40, "base": 2.58, "high": 2.83}
    R = L.results()
    for c in CASES:
        tot = L.get(R, "gw_total", year=Y, case=c)
        sites = tot - L.get(R, "untracked_it_mw", case=c) / 1000
        assert round(sites, 2) == want_sites[c]
        assert round(tot, 2) == want_total[c]


def test_calculator_reproduces_results():
    tk = L.tokenomics_dir()
    if tk and tk not in sys.path:
        sys.path.insert(0, tk)
    pytest.importorskip("calc.model")
    m, _ = L.run_calculator(tk)
    header, rows = m.result_rows()
    path = os.path.join(L.DATA, "results", "ledger.csv")
    with open(path, newline="", encoding="utf-8") as f:
        stored = list(csv.reader(f))
    assert stored[0] == header
    assert stored[1:] == [[str(x) for x in r] for r in rows]
    # 警告只能是固定的兩類：佔位格標「待證據」（4）、參考任務長度缺區間（8）
    assert len(m.warnings) == 12, m.warnings
    assert all(("tok_gw_year tag 為過渡值" in w) or ("task_isl" in w) or ("task_osl" in w) for w in m.warnings)


def test_site_averages_reproducible_from_epoch_timelines():
    tk = L.tokenomics_dir()
    if not tk:
        pytest.skip("找不到 Tokenomics clone")
    import datetime as dt
    path = os.path.join(tk, "docs", "evidence", "20261024_J7_OpenAI站點MW", "epoch_openai_sites_timelines.csv")
    pts = {}
    for r in L.read_csv(path):
        pts.setdefault(r["site"], []).append((dt.date.fromisoformat(r["date"]), float(r["it_mw"])))
    T = L.inputs_table()
    days = [dt.date(2026, 1, 1) + dt.timedelta(i) for i in range(365)]

    def val(p, d):
        v = 0.0
        for t, m in sorted(p):
            if t <= d:
                v = m
        return v
    for k, row in T["epoch_it_mw_avg"].items():
        site = dict(k)["site"]
        if site == "untracked_legacy":
            continue
        name = row["note_zh"].split("Epoch 站點 ")[1].split("（OpenAI 標記")[0]
        p = pts[name]
        if site == "abilene":  # P0-E 表二：依 Epoch 2026-11-01 頁面更新
            p = [x for x in p if x[0] < dt.date(2026, 5, 23)] + [
                (dt.date(2026, 5, 23), 412.0), (dt.date(2026, 9, 10), 618.0), (dt.date(2026, 11, 1), 824.0)]
        avg = sum(val(p, d) for d in days) / 365
        assert abs(avg - float(row["value"])) < 1e-3, site
        e25 = float(T["epoch_it_mw_end2025"][frozenset({"site": site}.items())]["value"])
        assert abs(val(p, dt.date(2025, 12, 31)) - e25) < 1e-9, site
