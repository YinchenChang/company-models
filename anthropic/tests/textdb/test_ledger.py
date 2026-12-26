"""每 GW 產出帳的檢查（anthropic/textdb；v0.4）。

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
INPUT_FILES = ["ledger.csv", "ledger_fleet.csv", "tokenomics_engine.csv"]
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
    path = os.path.join(ROOT, "..", "docs", "reports", "20261212_每GW產出帳_v0.4.html")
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

    def per_gw(chip, ec):
        """{level: M tok/年/GW}；不可達的等級不出現"""
        if chip == "Trn23":
            s = inp["amzn_trn3_share"][k(ecase=ec)]
            t2, t3 = per_gw("Trn2", ec), per_gw("Trn3", ec)
            return {lv: (1 - s) * t2.get(lv, 0.0) + s * t3[lv] for lv in dm["level"]}
        if inp["has_output_model"][k(chip=chip)] <= 0:
            return None
        ok = [lv for lv in dm["level"] if inp["tok_ok"][k(chip=chip, level=lv)] > 0]
        tot = sum(mix[lv] for lv in ok)
        share = {lv: mix[lv] / tot for lv in ok}
        T = 1 / sum(share[lv] / inp["tok_gw_year"][k(chip=chip, level=lv, ecase=ec)] for lv in ok)
        return {lv: T * share[lv] for lv in ok}

    for case in dm["case"]:
        for ec in dm["ecase"]:
            gw = {}
            for c in dm["chip"]:
                gw[c] = sum(inp["site_it_mw"][k(site=s, year=yr, case=case)] * inp["site_chip"][k(site=s, chip=c)]
                            for s in dm["site"]) / 1000
            total = sum(gw.values())
            ideal_serve = ideal_paid = rev = 0.0
            for c in dm["chip"]:
                t = per_gw(c, ec)
                if t is None:
                    continue
                for lv, x in t.items():
                    ideal_serve += gw[c] * serve * x
                    ideal_paid += gw[c] * paid * x
                    rev += gw[c] * paid * x * (1 - h) * a * price[lv] / 1e6
            frac = one("period_months") / 12
            out[(case, ec)] = {
                "ideal_tok_serve_total": ideal_serve, "ideal_tok_paid_total": ideal_paid,
                "theory_tok_paid_total": ideal_paid * (1 - h),
                "actual_tok_paid_total": ideal_paid * (1 - h) * a,
                "actual_tok_serve_total": ideal_serve * (1 - h) * a,
                "revenue_list_basis": rev,
                "ratio_reported_to_list": one("revenue_9m") / (rev * frac),
            }
            out[case] = {"gw_total": total,
                         "revenue_per_gw_year": one("revenue_9m") / (total * frac),
                         "compute_exp_per_gw_year": one("compute_infra_exp_9m") / (total * frac)}
    return out


def test_independent_recompute_matches_results():
    res, ind = results(), recompute()
    bad = []
    for lv, v in ind["price_blend"].items():
        if not close(res["price_blend"][k(level=lv)], v):
            bad.append(f"price_blend[{lv}]")
    for key, vals in ind.items():
        if key == "price_blend":
            continue
        for name, v in vals.items():
            sel = dict(year="y2026", case=key) if isinstance(key, str) else dict(year="y2026", case=key[0], ecase=key[1])
            got = res[name][frozenset(sel.items())]
            if not close(got, v):
                bad.append(f"{name}{key}：結果表 {got!r}，獨立重算 {v!r}")
    assert not bad, "\n".join(bad)


def test_missing_output_marked():
    res = results()
    for ec in ("low", "base", "high"):
        assert res["mix_tok_gw_year"][k(chip="Other", ecase=ec)] == "缺產出模型"
        assert res["tok_gw_lvl"][k(chip="Trn2", level="L1", ecase=ec)] == "TTFT 不可達"


def test_case_endpoints_direction():
    """機隊情境、引擎情境各自與合併端點：低 ≤ 中心 ≤ 高。"""
    res = results()
    for name in ("ideal_tok_paid_total", "actual_tok_paid_total", "revenue_list_basis"):
        v = lambda c, e: res[name][k(year="y2026", case=c, ecase=e)]
        assert v("low", "low") <= v("base", "base") <= v("high", "high"), name
        assert v("low", "base") <= v("base", "base") <= v("high", "base"), name
        assert v("base", "low") <= v("base", "base") <= v("base", "high"), name
    g = lambda c: res["gw_total"][k(year="y2026", case=c)]
    assert g("low") <= g("base") <= g("high")
    assert res["check_case_order"][k(year="y2026")] == 1.0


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


# ------------------------------------------------------------------ v0.2：引擎值、名稱、HTML
def _tk_dir():
    tk = os.environ.get("TOKENOMICS_DIR")
    if not tk or not os.path.isdir(os.path.join(tk, "data", "results")):
        pytest.skip("沒有 TOKENOMICS_DIR")
    return tk


def test_engine_values_equal_tokenomics_results():
    """tokenomics_engine.csv 每列的值等於它 source 所寫的 Tokenomics 結果檔那一格（佔位 0 除外）。"""
    tk = _tk_dir()
    cache = {}
    bad = []
    for i, r in enumerate(read(os.path.join(DATA, "inputs", "tokenomics_engine.csv")), 2):
        src = r["source"]
        parts = src.split()
        fn = parts[3].split("/")[-1]
        if fn not in cache:
            cache[fn] = read(os.path.join(tk, "data", "results", fn))
        rest = " ".join(parts[4:])
        case = None
        if rest.startswith("case="):
            case, rest = rest.split(" ", 1)
            case = case.split("=")[1]
        name, sel = rest.split("[", 1)
        sel = dict(x.split("=") for x in sel.rstrip("]").split(","))
        hit = [x for x in cache[fn] if x["name"] == name and all(x.get(kk) == vv for kk, vv in sel.items())
               and (case is None or x["case"] == case)]
        assert len(hit) == 1, (i, src)
        want = hit[0]["value"]
        try:
            ok = close(float(want), float(r["value"]))
        except ValueError:  # 引擎為文字（不可達）：本帳必須是佔位 0
            ok = float(r["value"]) == 0 and "佔位" in r["note_zh"]
        if not ok:
            bad.append(f"tokenomics_engine.csv:{i} {r['value']} vs {want}")
    assert not bad, "\n".join(bad)


def test_names_list_matches_module():
    """data/ledger_names.csv（兩家共用名稱清單）與本模組的輸入、算式名稱一一對應。"""
    listed = {r["name"]: r for r in read(os.path.join(DATA, "ledger_names.csv"))}
    have = set(inputs()) | {r["name"] for r in read(os.path.join(DATA, "formulas", "ledger.csv"))}
    assert set(listed) == have, (sorted(set(listed) - have), sorted(have - set(listed)))
    for need in ("h_peak_reserve", "a_load_ratio", "level_mix", "tok_share_fresh", "tok_share_cached",
                 "tok_share_out", "site_it_mw", "site_chip", "fleet_it_mw"):
        assert listed[need]["shared"] == "1", need


def test_shared_names_exist_in_other_company():
    """另一家（openai/textdb）存在時，清單中 shared＝1 的名稱都要在那邊出現。"""
    other = os.path.normpath(os.path.join(ROOT, "..", "..", "openai", "textdb", "data"))
    if not os.path.isdir(other):
        pytest.skip("openai/textdb 不在本分支")
    names = set()
    for sub in ("inputs", "formulas"):
        for fn in os.listdir(os.path.join(other, sub)):
            if fn.endswith(".csv"):
                names |= {r["name"] for r in read(os.path.join(other, sub, fn))}
    shared = [r["name"] for r in read(os.path.join(DATA, "ledger_names.csv")) if r["shared"] == "1"]
    miss = [n for n in shared if n not in names]
    assert not miss, miss


def test_html_numbers_equal_results():
    """HTML 總表每個數字（data-name／data-key／data-v）等於結果表。"""
    import re
    path = os.path.join(ROOT, "..", "docs", "reports", "20261212_每GW產出帳_v0.4.html")
    if not os.path.exists(path):
        pytest.skip("HTML 尚未產生")
    text = open(path, encoding="utf-8").read()
    res = results()
    cells = re.findall(r'data-name="([a-z0-9_]+)" data-key="([^"]*)" data-v="([^"]*)"', text)
    assert len(cells) >= 30
    for name, key, v in cells:
        sel = frozenset(tuple(x.split("=")) for x in key.split(";") if x)
        got = res[name][sel]
        assert (close(got, float(v)) if isinstance(got, float) else got == v), (name, key, got, v)


def _plain(text, md=False):
    import re
    if md:
        return re.sub(r"`[^`]*`", "", text)
    t = re.sub(r"<code>.*?</code>", "", text, flags=re.S)
    t = re.sub(r'data-[a-z]+="[^"]*"', "", t)
    return re.sub(r"<[^>]+>", "", t)


def test_wording_html_and_md():
    """v0.3 起：等級寫「一級到四級」（L1–L4 只留在名稱與算式裡）；不出現「京」「換算係數」「反推係數」。"""
    import re
    rep = os.path.join(ROOT, "..", "docs", "reports")
    for fn, md in (("20261212_每GW產出帳_v0.4.html", False), ("20261212_每GW產出帳_v0.4.md", True)):
        p = os.path.join(rep, fn)
        if not os.path.exists(p):
            pytest.skip(f"{fn} 尚未產生")
        t = _plain(open(p, encoding="utf-8").read(), md)
        assert not re.findall(r"L[1-4]", t), (fn, re.findall(r".{0,20}L[1-4].{0,10}", t)[:5])
        for w in ("京", "換算係數", "反推係數"):
            assert w not in t, (fn, w)


# ------------------------------------------------------------------ v0.4：改前改後
ARCH = os.path.join(ROOT, "archive", "v0.3")


def test_before_after_numbers_equal_archive():
    """HTML「改前、改後」的改前值（data-oname／data-okey／data-ov）等於 v0.3 原樣存檔；引擎輸入的改前、改後值等於存檔與現行輸入表。"""
    import re
    path = os.path.join(ROOT, "..", "docs", "reports", "20261212_每GW產出帳_v0.4.html")
    if not os.path.exists(path):
        pytest.skip("HTML 尚未產生")
    text = open(path, encoding="utf-8").read()
    old = {}
    for r in read(os.path.join(ARCH, "results_ledger.csv")):
        key = frozenset((c, r[c]) for c in r if c not in ("name", "value", "unit") and r[c])
        old.setdefault(r["name"], {})[key] = r["value"]
    cells = re.findall(r'data-oname="([a-z0-9_]+)" data-okey="([^"]*)" data-ov="([^"]*)"', text)
    assert len(cells) >= 30
    for name, key, v in cells:
        sel = frozenset(tuple(x.split("=")) for x in key.split(";") if x)
        assert old[name][sel] == v, (name, key)
    oeng = {(r["chip"], r["level"], r["ecase"]): r["value"] for r in read(os.path.join(ARCH, "inputs_tokenomics_engine.csv"))}
    neng = {(r["chip"], r["level"], r["ecase"]): r["value"] for r in read(os.path.join(DATA, "inputs", "tokenomics_engine.csv"))}
    oc = re.findall(r'data-oeng="([^"]*)" data-ov="([^"]*)"', text)
    nc = re.findall(r'data-eng="([^"]*)" data-v="([^"]*)"', text)
    assert len(oc) >= 20 and len(nc) == len(oc)
    for k_, v in oc:
        assert oeng[tuple(k_.split(";"))] == v, k_
    for k_, v in nc:
        assert neng[tuple(k_.split(";"))] == v, k_


def test_only_trainium_engine_rows_changed_vs_v03():
    """v0.4 只改引擎值：與 v0.3 存檔相比，數值有變的引擎列只有 Trainium2、Trainium3。"""
    oeng = {(r["chip"], r["level"], r["ecase"]): r for r in read(os.path.join(ARCH, "inputs_tokenomics_engine.csv"))}
    for r in read(os.path.join(DATA, "inputs", "tokenomics_engine.csv")):
        o = oeng[(r["chip"], r["level"], r["ecase"])]
        if r["chip"] not in ("Trn2", "Trn3"):
            assert (o["value"], o["low"], o["high"]) == (r["value"], r["low"], r["high"]), r["chip"]
