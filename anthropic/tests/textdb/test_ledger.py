"""每 GW 產出帳 v0.1 的檢查（anthropic/textdb）。

- 用途占比相加為 1；Analogy／Assumed 都有區間。
- 計算器可用時：以 Tokenomics `calc/` 重算，結果表逐格相同、--strict 無警告。
  計算器的位置：環境變數 TOKENOMICS_DIR（Tokenomics 的 clone），找不到就跳過。
- 不依賴計算器的獨立重算：只用 Python 標準函式庫，從輸入表直接重算六格的主要結果，
  與結果表比對（相對誤差 ≤ 1e-9）。
"""
import csv
import math
import os
import sys

import pytest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.normpath(os.path.join(HERE, "..", "..", "textdb"))
DATA = os.path.join(ROOT, "data")
INPUT_FILES = ["ledger.csv", "ledger_fleet.csv", "_bridge_tokenomics.csv"]
FIXED = {"name", "value", "unit", "tag", "low", "high", "source", "date", "note_zh",
         "source2", "label_zh", "tag_note"}
REL = 1e-9


def read(path):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def dims():
    out = {}
    for r in read(os.path.join(DATA, "dims.csv")):
        out.setdefault(r["dim"], []).append((float(r["order"]), r["key"]))
    return {d: [k for _, k in sorted(v)] for d, v in out.items()}


def inputs():
    """name -> {frozenset((dim, key)…): value}"""
    out = {}
    for fn in INPUT_FILES:
        for r in read(os.path.join(DATA, "inputs", fn)):
            key = frozenset((c, r[c]) for c in r if c not in FIXED and (r[c] or "").strip())
            out.setdefault(r["name"], {})[key] = float(r["value"])
    return out


def results():
    out = {}
    for r in read(os.path.join(DATA, "results", "ledger.csv")):
        key = frozenset((c, r[c]) for c in r if c not in ("name", "value", "unit") and r[c])
        v = r["value"]
        try:
            v = float(v)
        except ValueError:
            pass
        out.setdefault(r["name"], {})[key] = v
    return out


def close(a, b):
    if a == b:
        return True
    return abs(a - b) <= REL * max(abs(a), abs(b))


def k(**kw):
    return frozenset(kw.items())


# ------------------------------------------------------------------ 規格檢查
def test_tags_and_ranges():
    """每個輸入都有標記；主標記含 Analogy 或 Assumed 的一律有 low、high，且 low ≤ value ≤ high。"""
    std = {"Verified", "Interested-party", "Analogy", "Assumed", "Derived"}
    bad = []
    for fn in INPUT_FILES:
        for i, r in enumerate(read(os.path.join(DATA, "inputs", fn)), 2):
            core = r["tag"].split("（")[0].split("(")[0]
            parts = [p.strip() for p in core.split("／")]
            if not parts or any(p not in std for p in parts):
                bad.append(f"{fn}:{i} 標記 {r['tag']!r}")
                continue
            if {"Analogy", "Assumed"} & set(parts):
                if not (r["low"].strip() and r["high"].strip()):
                    bad.append(f"{fn}:{i} {r['name']} 缺 low/high")
                elif not float(r["low"]) <= float(r["value"]) <= float(r["high"]):
                    bad.append(f"{fn}:{i} {r['name']} 值不在區間內")
            if not r["source"].strip():
                bad.append(f"{fn}:{i} {r['name']} 缺 source")
    assert not bad, "\n".join(bad)


def test_use_shares_sum_to_one():
    inp, res = inputs(), results()
    one = lambda n: inp[n][frozenset()]
    paid = one("cost_of_revenue_9m") / one("compute_infra_exp_9m")
    free = (one("sm_func_9m") - one("sm_partner_nature_9m")) / one("compute_infra_exp_9m")
    research = 1 - paid - free - one("internal_share") - one("idle_share")
    assert research >= 0
    assert close(paid + free + one("internal_share") + one("idle_share") + research, 1.0)
    shares = res["use_share"]
    assert close(sum(shares.values()), 1.0)
    assert res["check_use_sum"][k(year="y2026")] == 1.0
    assert close(shares[k(year="y2026", use="serve_paid")], paid)
    assert close(shares[k(year="y2026", use="research")], research)


def test_each_site_one_chip():
    inp, dm = inputs(), dims()
    for s in dm["site"]:
        assert sum(inp["site_chip"][k(site=s, chip=c)] for c in dm["chip"]) == 1, s


def test_no_reverse_terms_in_html():
    path = os.path.join(ROOT, "..", "docs", "reports", "20261212_每GW產出帳_v0.1.html")
    if not os.path.exists(path):
        pytest.skip("HTML 尚未產生")
    text = open(path, encoding="utf-8").read()
    for word in ("換算係數", "反推係數"):
        assert word not in text


# ------------------------------------------------------------------ 獨立重算（不依賴計算器）
def recompute():
    inp, dm = inputs(), dims()
    one = lambda n: inp[n][frozenset()]
    yr = "y2026"
    out = {}
    paid = one("cost_of_revenue_9m") / one("compute_infra_exp_9m")
    free = (one("sm_func_9m") - one("sm_partner_nature_9m")) / one("compute_infra_exp_9m")
    serve = paid + free
    h, a = one("h_peak_reserve"), one("a_load_ratio")
    ch = one("cache_hit")
    price = {}
    for lv in dm["level"]:
        isl = inp["ref_isl"][k(level=lv)]
        osl = inp["ref_osl"][k(level=lv)]
        sin = isl / (isl + osl)
        price[lv] = (sin * ((1 - ch) * inp["price_in"][k(level=lv)] + ch * inp["price_cache_read"][k(level=lv)])
                     + (1 - sin) * inp["price_out"][k(level=lv)])
    out["price_blend"] = price
    mix = {lv: inp["level_mix"][k(level=lv)] for lv in dm["level"]}
    for case in dm["case"]:
        gw = {}
        for c in dm["chip"]:
            gw[c] = sum(inp["site_it_mw"][k(site=s, year=yr, case=case)] * inp["site_chip"][k(site=s, chip=c)]
                        for s in dm["site"]) / 1000
        total = sum(gw.values())
        modeled = sum(gw[c] for c in dm["chip"] if inp["has_output_model"][k(chip=c)] > 0)
        ideal_serve = ideal_paid = rev = 0.0
        for c in dm["chip"]:
            if inp["has_output_model"][k(chip=c)] <= 0:
                continue
            per_gw = 1 / sum(mix[lv] / inp["tok_gw_year"][k(chip=c, level=lv)] for lv in dm["level"])
            for lv in dm["level"]:
                ideal_serve += gw[c] * serve * per_gw * mix[lv]
                tok_paid = gw[c] * paid * per_gw * mix[lv]
                ideal_paid += tok_paid
                rev += tok_paid * (1 - h) * a * price[lv] / 1e6
        frac = one("period_months") / 12
        out[case] = {
            "gw_total": total, "gw_modeled": modeled,
            "ideal_tok_serve_total": ideal_serve, "ideal_tok_paid_total": ideal_paid,
            "theory_tok_paid_total": ideal_paid * (1 - h),
            "actual_tok_paid_total": ideal_paid * (1 - h) * a,
            "actual_tok_serve_total": ideal_serve * (1 - h) * a,
            "revenue_list_basis": rev,
            "ratio_reported_to_list": one("revenue_9m") / (rev * frac),
            "revenue_per_gw_year": one("revenue_9m") / (total * frac),
            "compute_exp_per_gw_year": one("compute_infra_exp_9m") / (total * frac),
        }
    return out


def test_independent_recompute_matches_results():
    res, ind = results(), recompute()
    bad = []
    for lv, v in ind["price_blend"].items():
        if not close(res["price_blend"][k(level=lv)], v):
            bad.append(f"price_blend[{lv}]")
    for case in ("low", "base", "high"):
        for name, v in ind[case].items():
            got = res[name][k(year="y2026", case=case)]
            if not close(got, v):
                bad.append(f"{name}[{case}]：結果表 {got!r}，獨立重算 {v!r}")
    assert not bad, "\n".join(bad)


def test_missing_output_model_marked():
    res = results()
    for chip in ("Trn2", "Other"):
        assert res["mix_tok_gw_year"][k(chip=chip)] == "缺產出模型"


# ------------------------------------------------------------------ 計算器
def _calc():
    tk = os.environ.get("TOKENOMICS_DIR")
    if tk and os.path.isdir(os.path.join(tk, "calc")) and tk not in sys.path:
        sys.path.insert(0, tk)
    return pytest.importorskip("calc.model")


def test_calculator_reproduces_results_table():
    cm = _calc()
    m = cm.load("ledger", ROOT)
    m.compute()
    assert not m.warnings, m.warnings
    header, rows = m.result_rows()
    with open(os.path.join(DATA, "results", "ledger.csv"), newline="", encoding="utf-8") as f:
        on_disk = list(csv.reader(f))
    assert on_disk[0] == header
    assert on_disk[1:] == [[str(x) for x in r] for r in rows]
