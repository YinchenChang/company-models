"""OpenAI 每 GW 產出帳 v0.1：讀文字資料庫、呼叫 Tokenomics 計算器、獨立重算。

- 資料：openai/textdb/data/（dims、inputs/ledger.csv、inputs/ledger_fleet.csv、inputs/_bridge_tokenomics.csv、
  formulas/ledger.csv、results/ledger.csv）。
- 計算器：Tokenomics 的 calc/（以 TOKENOMICS_DIR 或 --tk 指定的唯讀 clone 當函式庫；不複製、不修改）。
  計算器 v0.1 只讀 inputs/<模組>.csv 與 _bridge_*.csv，所以本檔先把 ledger.csv 與 ledger_fleet.csv
  合成到暫存目錄再計算（v0.2 的 data/modules.csv 已登記 ledger_fleet.csv，合併後可直接讀）。
- 獨立重算：independent() 不用計算器，直接用 Python 照工作單六格重算，供測試比對與 HTML 的區間端點試算。
  這裡不寫任何參數數字；所有數值都從輸入表讀。
"""
import csv
import os
import shutil
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
TEXTDB = os.path.join(os.path.dirname(HERE), "textdb")
DATA = os.path.join(TEXTDB, "data")
FIXED = ["name", "value", "unit", "tag", "low", "high", "source", "date", "note_zh"]
INPUT_FILES = ["ledger.csv", "ledger_fleet.csv", "_bridge_tokenomics.csv"]


def read_csv(path):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def dims():
    out = {}
    for r in read_csv(os.path.join(DATA, "dims.csv")):
        out.setdefault(r["dim"], []).append((float(r["order"]), r["key"], r["label_zh"]))
    return {d: [(k, lab) for _, k, lab in sorted(v)] for d, v in out.items()}


def input_rows():
    """全部輸入列（含來源檔名），維度欄只保留有值者。"""
    rows = []
    for fn in INPUT_FILES:
        for r in read_csv(os.path.join(DATA, "inputs", fn)):
            d = {k: v for k, v in r.items() if k not in FIXED and (v or "").strip()}
            rows.append({**{k: r.get(k, "") for k in FIXED}, "dims": d, "file": fn})
    return rows


def inputs_table():
    """{name: {frozenset(dims.items()): row}}"""
    t = {}
    for r in input_rows():
        t.setdefault(r["name"], {})[frozenset(r["dims"].items())] = r
    return t


def tokenomics_dir(explicit=None):
    cands = [explicit, os.environ.get("TOKENOMICS_DIR"),
             os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(HERE))), "w-oai-tk")]
    for c in cands:
        if c and os.path.isdir(os.path.join(c, "calc")):
            return os.path.abspath(c)
    return None


def merged_root():
    """把 ledger.csv 與 ledger_fleet.csv 合成一個 inputs/ledger.csv（欄位取聯集）放在暫存目錄。"""
    tmp = tempfile.mkdtemp(prefix="ledger_calc_")
    os.makedirs(os.path.join(tmp, "data", "inputs"))
    os.makedirs(os.path.join(tmp, "data", "formulas"))
    os.makedirs(os.path.join(tmp, "data", "results"))
    shutil.copy(os.path.join(DATA, "dims.csv"), os.path.join(tmp, "data", "dims.csv"))
    shutil.copy(os.path.join(DATA, "formulas", "ledger.csv"), os.path.join(tmp, "data", "formulas", "ledger.csv"))
    shutil.copy(os.path.join(DATA, "inputs", "_bridge_tokenomics.csv"),
                os.path.join(tmp, "data", "inputs", "_bridge_tokenomics.csv"))
    rows, cols = [], list(FIXED)
    for fn in ("ledger.csv", "ledger_fleet.csv"):
        with open(os.path.join(DATA, "inputs", fn), newline="", encoding="utf-8") as f:
            rd = csv.DictReader(f)
            for c in rd.fieldnames:
                if c not in cols:
                    cols.append(c)
            rows += list(rd)
    with open(os.path.join(tmp, "data", "inputs", "ledger.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=cols, lineterminator="\n")
        w.writeheader()
        for r in rows:
            w.writerow({c: r.get(c, "") for c in cols})
    return tmp


def run_calculator(tk=None, write=False):
    """以 Tokenomics 計算器計算；write=True 時寫 openai/textdb/data/results/ledger.csv。回傳 (model, 結果檔路徑)。"""
    tk = tokenomics_dir(tk)
    if not tk:
        raise RuntimeError("找不到 Tokenomics clone（設 TOKENOMICS_DIR）")
    if tk not in sys.path:
        sys.path.insert(0, tk)
    from calc.model import load  # noqa: E402
    root = merged_root()
    try:
        m = load("ledger", root)
        m.compute()
        path = None
        if write:
            path = os.path.join(DATA, "results", "ledger.csv")
            m.write_results(path)
        return m, path
    finally:
        shutil.rmtree(root, ignore_errors=True)


def results():
    """讀結果表：{name: {frozenset(dims): value(float 或文字)}}"""
    out = {}
    for r in read_csv(os.path.join(DATA, "results", "ledger.csv")):
        d = {k: v for k, v in r.items() if k not in ("name", "value", "unit") and v}
        v = r["value"]
        try:
            v = float(v)
        except ValueError:
            pass
        out.setdefault(r["name"], {})[frozenset(d.items())] = v
    return out


def get(table, name, **kw):
    return table[name][frozenset(kw.items())]


# ------------------------------------------------------------------ 獨立重算（不用計算器）
def independent(case="base", override=None):
    """照工作單六格直接重算一個情境。override：{(name, frozenset(dims)): value}，供區間端點試算。
    回傳 dict（GW 依晶片、各格合計、營收、對照比值）。"""
    D = dims()
    T = inputs_table()
    ov = override or {}

    def v(name, **kw):
        key = frozenset(kw.items())
        if (name, key) in ov:
            return ov[(name, key)]
        return float(T[name][key]["value"])

    sites = [k for k, _ in D["site"]]
    chips = [k for k, _ in D["chip"]]
    levels = [k for k, _ in D["level"]]
    uses = [k for k, _ in D["use"]]
    y = "y2026"
    tracked = [s for s in sites if s != "untracked_legacy"]
    end25 = sum(v("epoch_it_mw_end2025", site=s) * v("openai_share", site=s, case=case) for s in tracked)
    untracked = v("friar_gw_2025end") * 1000 - end25
    fleet = {}
    for s in sites:
        mw = untracked if s == "untracked_legacy" else v("epoch_it_mw_avg", site=s, year=y) * v("openai_share", site=s, case=case)
        for c in chips:
            fleet[(s, c)] = mw * v("chip_frac", site=s, chip=c)
    gw = {c: sum(fleet[(s, c)] for s in sites) / 1000 for c in chips}
    share = {u: v("use_share", use=u, year=y) for u in uses}
    mix = {l: v("level_mix", level=l) for l in levels}
    blend = {}
    for c in chips:
        if c == "other":
            continue
        blend[c] = 1 / sum(mix[l] / v("tok_gw_year", chip=c, level=l) for l in levels)
    h, a = v("h_headroom"), v("a_load")
    serve = [u for u in uses if u not in ("research", "idle")]
    ideal = {u: sum(gw[c] * share[u] * blend[c] for c in blend) if u in serve else 0.0 for u in uses}
    theory = {u: ideal[u] * (1 - h) for u in uses}
    actual = {u: theory[u] * a for u in uses}
    ch = v("task_cache_hit")
    price = {}
    for l in levels:
        isl, osl = v("task_isl", level=l), v("task_osl", level=l)
        price[l] = (isl * (1 - ch) * v("price_in", level=l) + isl * ch * v("price_cache_read", level=l)
                    + osl * v("price_out", level=l)) / (isl + osl)
    rev_level = {l: actual["serve_paid"] * mix[l] * price[l] / 1e9 for l in levels}
    rev = sum(rev_level.values())
    gw_total = sum(gw.values())
    api = v("api_tok_per_min") * 60 * 24 * 365 / 1e6
    return dict(case=case, untracked_mw=untracked, tracked_end2025_mw=end25, fleet=fleet, gw=gw, gw_total=gw_total,
                gw_with_model=sum(gw[c] for c in blend), gw_no_model=gw.get("other", 0.0),
                share=share, share_sum=sum(share.values()), blend=blend, ideal=ideal, theory=theory, actual=actual,
                unit_price=price, rev_level=rev_level, revenue=rev,
                ratio_axios=v("rev_runrate_axios") / rev, ratio_wsj=v("rev_runrate_wsj") / rev,
                rev_per_gw_axios=v("rev_runrate_axios") / gw_total, rev_per_gw_wsj=v("rev_runrate_wsj") / gw_total,
                plan_compute_per_gw=v("plan_compute_2026") / gw_total,
                api_floor=api, ratio_api=api / actual["serve_paid"])


def range_inputs():
    """有 low／high 的輸入（Analogy、Assumed 等），供區間端點試算。"""
    out = []
    for r in input_rows():
        if (r["low"] or "").strip() and (r["high"] or "").strip():
            out.append(r)
    return out
