"""OpenAI 每 GW 產出帳 v0.3 的檢查。

1. 用途占比、等級占比相加為 1；每個站點恰好一種晶片（0／1）。
2. Analogy／Assumed 都有區間；low＝high 的格 note 必須寫「區間待補」（缺口清單固定）。
3. 引擎值等於 Tokenomics 結果檔（perf.csv 中心值、perf_cases.csv low／high）。
4. 名稱與 Anthropic 那份一致的清單（樣板名稱都在本帳；本帳不得再用 v0.1 舊名）。
5. 情境端點方向正確（機隊、引擎、兩者同向）。
6. 獨立重算（不用計算器）與結果表逐項相符；敏感度、必須成立什麼的結果檔可由獨立重算重現。
7. 結果可由 Tokenomics 計算器重算（找不到計算器時 pytest.importorskip 跳過）；計算器 overrides 抽查敏感度。
8. HTML 數字取自結果檔（抽查）；HTML 與報告沒有工作單禁用的兩個詞。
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

Y = L.Y
CS = L.CASES
K = L.K

# Anthropic v0.2 名稱清單（/home/claude/wo/ledger_names_anthropic.csv、anthropic/textdb/data/ledger_names.csv）中 shared＝1 的名稱
SHARED_NAMES = [
    "site_it_mw", "site_chip", "tok_gw_year", "internal_share", "idle_share", "h_peak_reserve", "a_load_ratio", "level_mix",
    "price_in", "price_cache_read", "price_out", "ref_isl", "ref_osl", "cache_hit", "tok_ok", "has_output_model",
    "current_model_gw", "contracted_no_physical_gw", "fleet_it_mw", "gw", "gw_total", "gw_modeled", "gw_no_model",
    "gw_modeled_share", "check_site_chip", "use_share", "use_share_sum", "check_use_sum", "check_research_nonneg",
    "gw_use", "gw_use_total", "serve_share", "mix_ok", "lvl_share", "tok_gw_lvl_chip", "tok_gw_lvl", "mix_tok_gw_year",
    "ideal_tok_serve", "ideal_tok_paid", "ideal_tok_serve_total", "ideal_tok_paid_total", "theory_tok_paid",
    "theory_tok_serve_total", "theory_tok_paid_total", "actual_tok_paid", "actual_tok_serve_total", "actual_tok_paid_total",
    "tok_share_fresh", "tok_share_cached", "tok_share_out", "price_blend", "revenue_chip_level", "revenue_list_basis",
    "avg_price_paid", "ratio_reported_to_list", "revenue_per_gw_year", "compute_exp_per_gw_year", "list_rev_per_gw_year",
    "paid_rev_per_paid_gw_list", "need_mult", "need_paid_share", "need_a", "need_h", "need_gw_total", "need_gw_ok",
    "engine_high_mult", "need_engine_ok", "pure_tok_gw", "rev_pure_level", "rev_best_level", "need_mix_ok",
    "cmp_model_gw", "cmp_ledger_gw", "cmp_diff_gw", "contracted_no_physical_count", "check_case_order",
]
OLD_NAMES = ["h_headroom", "a_load", "task_isl", "task_osl", "task_cache_hit", "chip_frac", "tok_gw_blend",
             "unit_price", "gw_with_output_model", "gw_no_output_model", "use_share_ok", "model_v067_gw",
             "tok_in_share"]


def close(a, b, rel=1e-9):
    return math.isclose(a, b, rel_tol=rel, abs_tol=1e-9)


def all_names():
    names = {r["name"] for r in L.input_rows()}
    names |= {r["name"] for r in L.read_csv(os.path.join(L.DATA, "formulas", "ledger.csv"))}
    return names


def test_use_share_and_level_mix_sum_to_one():
    T = L.inputs_table()
    R = L.results()
    assert close(sum(L.get(R, "use_share", use=u, year=Y) for u, _ in L.dims()["use"]), 1.0)
    assert close(sum(float(r["value"]) for r in T["level_mix"].values()), 1.0)
    assert L.get(R, "check_use_sum", year=Y) == 1 and L.get(R, "check_research_nonneg", year=Y) == 1
    assert L.get(R, "check_case_order", year=Y) == 1


def test_site_chip_is_zero_one_and_unique():
    T = L.inputs_table()
    R = L.results()
    for site, _ in L.dims()["site"]:
        vals = [float(r["value"]) for k, r in T["site_chip"].items() if dict(k)["site"] == site]
        assert all(v in (0.0, 1.0) for v in vals) and sum(vals) == 1, site
        assert L.get(R, "check_site_chip", site=site) == 1


def test_analogy_assumed_have_ranges_and_degenerate_ones_are_flagged():
    pending = []
    for r in L.input_rows():
        if r["tag"] in ("Analogy", "Assumed"):
            assert (r["low"] or "").strip() and (r["high"] or "").strip(), (r["name"], r["dims"])
            lo, hi, v = float(r["low"]), float(r["high"]), float(r["value"])
            assert lo <= v <= hi, (r["name"], r["dims"])
            if lo == hi and r["name"] != "openai_share":
                assert "區間待補" in r["note_zh"], (r["name"], r["dims"])
                pending.append(r["name"])
    # 缺口：Epoch 站點 MW（2026 平均、2025 年底、v0.3 兩個時點，各 14 站）、參考任務長度（4 級 × 2）
    assert sorted(set(pending)) == ["epoch_it_mw_avg", "epoch_it_mw_end2025", "epoch_it_mw_pt", "ref_isl", "ref_osl"]
    assert len(pending) == 14 * 4 + 8


def test_every_input_tagged_only_placeholders_transitional():
    for r in L.input_rows():
        assert r["tag"], r
        if r["tag"] == "待證據":
            assert r["name"] == "tok_gw_year" and r["dims"]["chip"] == "Other", r


def test_engine_values_equal_tokenomics_results():
    tk = L.tokenomics_dir()
    if not tk:
        pytest.skip("找不到 Tokenomics clone")
    base = {(x["chip"], x["tier"]): float(x["value"]) for x in L.read_csv(os.path.join(tk, "data", "results", "perf.csv"))
            if x["name"] == "tok_gw_year"}
    cases = {(x["case"], x["chip"], x["tier"]): float(x["value"]) for x in L.read_csv(os.path.join(tk, "data", "results", "perf_cases.csv"))
             if x["name"] == "tok_gw_year"}
    lv2t = {"L1": "Astra", "L2": "Sol", "L3": "Terra", "L4": "Luna"}
    n = 0
    for k, r in L.inputs_table()["tok_gw_year"].items():
        d = dict(k)
        if d["chip"] == "Other":
            continue
        want = base[(d["chip"], lv2t[d["level"]])] if d["ecase"] == "base" else cases[(d["ecase"], d["chip"], lv2t[d["level"]])]
        assert float(r["value"]) == want, d
        assert "Tokenomics" in r["source"] and ("perf.csv" in r["source"] or "perf_cases.csv" in r["source"])
        n += 1
    assert n == 3 * 4 * 3


def test_names_match_anthropic_template():
    names = all_names()
    missing = [n for n in SHARED_NAMES if n not in names]
    assert not missing, missing
    old = [n for n in OLD_NAMES if n in names]
    assert not old, old
    p = "/home/claude/wo/ledger_names_anthropic.csv"
    if os.path.exists(p):  # 樣板清單在本機時：shared＝1 的名稱都要在本帳
        tmpl = {r["name"] for r in L.read_csv(p) if r.get("shared") == "1"}
        assert tmpl <= names, tmpl - names
    assert "ecase" in L.dims() and "eng" not in L.dims()


def test_endpoint_directions():
    R = L.results()
    for name in ("revenue_list_basis", "actual_tok_paid_total", "ideal_tok_paid_total"):
        g = lambda c, e: L.get(R, name, year=Y, case=c, ecase=e)  # noqa: E731
        for e in CS:
            assert g("low", e) <= g("base", e) <= g("high", e), (name, e)
        for c in CS:
            assert g(c, "low") <= g(c, "base") <= g(c, "high"), (name, c)
        assert g("low", "low") <= g("base", "base") <= g("high", "high")
    gt = [L.get(R, "gw_total", year=Y, case=c) for c in CS]
    assert gt[0] <= gt[1] <= gt[2]


def test_independent_recalc_matches_results():
    R = L.results()
    for c in CS:
        for e in CS:
            x = L.independent(c, e)
            assert close(L.get(R, "gw_total", year=Y, case=c), x["gw_total"])
            assert close(L.get(R, "gw_modeled", year=Y, case=c), x["gw_modeled"])
            for chip, v in x["gw"].items():
                assert close(L.get(R, "gw", chip=chip, year=Y, case=c), v), chip
            assert close(L.get(R, "untracked_it_mw", case=c), x["untracked_mw"])
            assert close(L.get(R, "ideal_tok_paid_total", year=Y, case=c, ecase=e), x["ideal_paid"])
            assert close(L.get(R, "ideal_tok_serve_total", year=Y, case=c, ecase=e), x["ideal_serve"])
            assert close(L.get(R, "theory_tok_paid_total", year=Y, case=c, ecase=e), x["theory_paid"])
            assert close(L.get(R, "actual_tok_paid_total", year=Y, case=c, ecase=e), x["actual_paid"])
            assert close(L.get(R, "actual_tok_serve_total", year=Y, case=c, ecase=e), x["actual_serve"])
            assert close(L.get(R, "revenue_list_basis", year=Y, case=c, ecase=e), x["revenue"])
            for k, rr in x["ratio"].items():
                assert close(L.get(R, "ratio_reported_to_list", claim=k, year=Y, case=c, ecase=e), rr)
            assert close(L.get(R, "ratio_api_floor_to_paid", year=Y, case=c, ecase=e), x["ratio_api"])
    for lv, p in L.independent()["price"].items():
        assert close(L.get(R, "price_blend", level=lv), p)
    for k, v in R["ideal_tok_paid"].items():
        if dict(k)["chip"] == "Other":
            assert v == "缺產出模型"


def test_fleet_totals_match_p0e_table2():
    want_sites = {"low": 1.01, "base": 1.41, "high": 2.06}
    want_total = {"low": 2.40, "base": 2.58, "high": 2.83}
    R = L.results()
    for c in CS:
        tot = L.get(R, "gw_total", year=Y, case=c)
        assert round(tot - L.get(R, "untracked_it_mw", case=c) / 1000, 2) == want_sites[c]
        assert round(tot, 2) == want_total[c]


def test_aux_results_reproducible():
    rows = L.read_csv(os.path.join(L.DATA, "results", "ledger_sens.csv"))
    fresh = L.sensitivity_rows()
    assert len(rows) == len(fresh)
    for r, (sid, _, _, side, x) in zip(rows, fresh):
        assert r["id"] == sid and r["side"] == side
        assert close(float(r["revenue_list_basis"]), x["revenue"])
    # 「必須成立什麼」：把結果表的須為值代回獨立重算，供給面等於說法
    R = L.results()
    b = L.independent()
    for k in b["claims"]:
        need_a = L.get(R, "need_a", claim=k, year=Y, case="base", ecase="base")
        need_h = L.get(R, "need_h", claim=k, year=Y, case="base", ecase="base")
        need_p = L.get(R, "need_paid_share", claim=k, year=Y, case="base", ecase="base")
        for ov in ({("a_load_ratio", K()): need_a}, {("h_peak_reserve", K()): need_h}, {("paid_share", K()): need_p}):
            assert close(L.independent("base", "base", ov)["revenue"], b["claims"][k], 1e-9)
        mult = L.get(R, "need_mult", claim=k, year=Y, case="base", ecase="base")
        assert close(L.independent("base", "base", {("_scale_tok", K()): mult})["revenue"], b["claims"][k], 1e-9)


def test_calculator_reproduces_results_and_overrides():
    tk = L.tokenomics_dir()
    if tk and tk not in sys.path:
        sys.path.insert(0, tk)
    pytest.importorskip("calc.model")
    m, _ = L.run_calculator(tk)
    header, rows = m.result_rows()
    with open(os.path.join(L.DATA, "results", "ledger.csv"), newline="", encoding="utf-8") as f:
        stored = list(csv.reader(f))
    assert stored[0] == header
    assert stored[1:] == [[str(x) for x in r] for r in rows]
    assert len(m.warnings) == 12 and all("待證據" in w for w in m.warnings), m.warnings
    T = L.inputs_table()
    hi = float(T["a_load_ratio"][K()]["high"])
    vals = m.compute({"a_load_ratio": {(): hi}})
    got = vals["revenue_list_basis"][(Y, "base", "base")]
    assert close(got, L.independent("base", "base", {("a_load_ratio", K()): hi})["revenue"])


def test_site_averages_reproducible_from_epoch_timelines():
    tk = L.tokenomics_dir()
    if not tk:
        pytest.skip("找不到 Tokenomics clone")
    import datetime as dt
    path = os.path.join(tk, "docs", "evidence", "20261024_J7_OpenAI站點MW", "epoch_openai_sites_timelines.csv")
    pts = {}
    for r in L.read_csv(path):
        pts.setdefault(r["site"], []).append((dt.date.fromisoformat(r["date"]), float(r["it_mw"])))
    days = [dt.date(2026, 1, 1) + dt.timedelta(i) for i in range(365)]

    def val(p, d):
        v = 0.0
        for t, m in sorted(p):
            if t <= d:
                v = m
        return v
    T = L.inputs_table()
    for k, row in T["epoch_it_mw_avg"].items():
        site = dict(k)["site"]
        if site == "untracked_legacy":
            continue
        name = row["note_zh"].split("Epoch 站點 ")[1].split("（OpenAI 標記")[0]
        p = pts[name]
        if site == "abilene":
            p = [x for x in p if x[0] < dt.date(2026, 5, 23)] + [
                (dt.date(2026, 5, 23), 412.0), (dt.date(2026, 9, 10), 618.0), (dt.date(2026, 11, 1), 824.0)]
        assert abs(sum(val(p, d) for d in days) / 365 - float(row["value"])) < 1e-3, site
        assert abs(val(p, dt.date(2025, 12, 31)) - float(T["epoch_it_mw_end2025"][K(site=site)]["value"])) < 1e-9
        for asof, d in (("sep30", dt.date(2026, 9, 30)), ("nov30", dt.date(2026, 11, 30))):
            assert abs(val(p, d) - float(T["epoch_it_mw_pt"][K(site=site, asof=asof)]["value"])) < 1e-9, (site, asof)


def test_html_numbers_come_from_results_and_no_forbidden_words():
    p = os.path.join(OPENAI, "docs", "reports", "20261212_每GW產出帳_v0.3.html")
    txt = open(p, encoding="utf-8").read()
    R = L.results()
    rev = L.get(R, "revenue_list_basis", year=Y, case="base", ecase="base")
    assert f"{rev / 1000:,.1f} 十億美元" in txt
    assert f"{L.get(R, 'gw_total', year=Y, case='base'):,.3f} GW" in txt
    for q in ("換算係數", "反推係數"):
        assert q not in txt
    md = os.path.join(OPENAI, "docs", "reports", "20261212_每GW產出帳_v0.3.md")
    if os.path.exists(md):
        t = open(md, encoding="utf-8").read()
        assert "換算係數" not in t and "反推係數" not in t
        import re
        plain = re.sub(r"`[^`]*`", "", t)
        assert "京" not in plain
        assert not re.findall(r"L[1-4]", plain), re.findall(r".{0,20}L[1-4].{0,10}", plain)[:5]
    import re
    body = re.sub(r"<code>.*?</code>", "", txt, flags=re.S)
    body = re.sub(r"<[^>]+>", "", body)
    assert "京" not in body
    assert not re.findall(r"L[1-4]", body), re.findall(r".{0,20}L[1-4].{0,10}", body)[:5]
    # v0.3 同時點對照與設施口徑情境的數字取自結果檔
    for k in ("axios", "wsj"):
        assert f"{L.get(R, 'ratio_reported_to_list_sametime', claim=k, year=Y, case='base', ecase='base'):.2f} 倍" in txt
    for a in ("sep30", "nov30"):
        assert f"{L.get(R, 'revenue_list_basis_pt', asof=a, year=Y, case='base', ecase='base') / 1000:,.1f} 十億美元" in txt
        assert f"{L.get(R, 'gw_total_pt', asof=a, case='base'):,.3f} GW" in txt
    assert f"{L.get(R, 'revenue_list_basis_fac', year=Y, case='base', ecase='base') / 1000:,.1f} 十億美元" in txt


def test_same_time_comparison_v03():
    """C1：同時點對照可由獨立重算重現；每個說法只配一個時點（Axios→9 月底、WSJ→11 月底）。"""
    R = L.results()
    T = L.inputs_table()
    pair = {}
    for k, r in T["claim_asof"].items():
        if float(r["value"]) == 1:
            pair.setdefault(dict(k)["claim"], []).append(dict(k)["asof"])
    assert pair == {"axios": ["sep30"], "wsj": ["nov30"]}
    for c in CS:
        for ec in CS:
            for a in ("sep30", "nov30"):
                x = L.independent(c, ec, asof=a)
                assert close(L.get(R, "revenue_list_basis_pt", asof=a, year=Y, case=c, ecase=ec), x["revenue"])
            for k, (a,) in pair.items():
                x = L.independent(c, ec, asof=a)
                assert close(L.get(R, "ratio_reported_to_list_sametime", claim=k, year=Y, case=c, ecase=ec), x["ratio"][k])
                # 時點機隊大於全年平均：同時點倍數較小（原做法高估缺口）
                assert L.get(R, "ratio_reported_to_list_sametime", claim=k, year=Y, case=c, ecase=ec) < \
                    L.get(R, "ratio_reported_to_list", claim=k, year=Y, case=c, ecase=ec)


def test_facility_basis_scenario_v03():
    """C3：1.9 GW 若是設施口徑，供給面＝把 friar 改成 1.9 ÷ PUE 的獨立重算。"""
    R = L.results()
    T = L.inputs_table()
    fr = float(T["friar_gw_2025end"][K()]["value"])
    pue = float(T["pue_if_facility"][K()]["value"])
    for c in CS:
        for ec in CS:
            x = L.independent(c, ec, {("friar_gw_2025end", K()): fr / pue})
            assert close(L.get(R, "revenue_list_basis_fac", year=Y, case=c, ecase=ec), x["revenue"])
