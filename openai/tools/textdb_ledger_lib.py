"""OpenAI 每 GW 產出帳 v0.3：讀文字資料庫、呼叫 Tokenomics 計算器、獨立重算、敏感度與「必須成立什麼」。

- 資料：openai/textdb/data/（dims、inputs/ledger.csv、inputs/ledger_fleet.csv、inputs/tokenomics_engine.csv、
  formulas/ledger.csv、results/ledger.csv、results/ledger_sens.csv）。
- 計算器：Tokenomics 的 calc/（規格 v0.2；以 TOKENOMICS_DIR 或 --tk 指定的唯讀 clone 當函式庫；不複製、不修改）。
  textdb/data/modules.csv 登記本模組讀額外輸入檔 ledger_fleet.csv 與 tokenomics_engine.csv。
- 獨立重算：independent() 不用計算器，直接用 Python 照六格重算一組（機隊情境, 引擎情境），供測試比對、
  敏感度試算。這裡不寫任何參數數字；所有數值都從輸入表讀。
"""
import csv
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
TEXTDB = os.path.join(os.path.dirname(HERE), "textdb")
DATA = os.path.join(TEXTDB, "data")
FIXED = ["name", "value", "unit", "tag", "low", "high", "source", "date", "note_zh"]
INPUT_FILES = ["ledger.csv", "ledger_fleet.csv", "tokenomics_engine.csv", "ledger_asof.csv"]
Y = "y2026"
CASES = ["low", "base", "high"]


def read_csv(path):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def dims():
    out = {}
    for r in read_csv(os.path.join(DATA, "dims.csv")):
        out.setdefault(r["dim"], []).append((float(r["order"]), r["key"], r["label_zh"]))
    return {d: [(k, lab) for _, k, lab in sorted(v)] for d, v in out.items()}


def input_rows():
    rows = []
    for fn in INPUT_FILES:
        for r in read_csv(os.path.join(DATA, "inputs", fn)):
            d = {k: v for k, v in r.items() if k not in FIXED and (v or "").strip()}
            rows.append({**{k: r.get(k, "") for k in FIXED}, "dims": d, "file": fn})
    return rows


def inputs_table():
    t = {}
    for r in input_rows():
        t.setdefault(r["name"], {})[frozenset(r["dims"].items())] = r
    return t


def K(**kw):
    return frozenset(kw.items())


def tokenomics_dir(explicit=None):
    cands = [explicit, os.environ.get("TOKENOMICS_DIR"),
             os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(HERE))), "w-oai-tk")]
    for c in cands:
        if c and os.path.isdir(os.path.join(c, "calc")):
            return os.path.abspath(c)
    return None


def load_calculator(tk=None):
    tk = tokenomics_dir(tk)
    if not tk:
        raise RuntimeError("找不到 Tokenomics clone（設 TOKENOMICS_DIR）")
    if tk not in sys.path:
        sys.path.insert(0, tk)
    from calc.model import load  # noqa: E402
    return load("ledger", TEXTDB)


def run_calculator(tk=None, write=False):
    m = load_calculator(tk)
    m.compute()
    path = m.write_results() if write else None
    return m, path


def _num(v):
    try:
        return float(v)
    except ValueError:
        return v


def read_results(fn="ledger.csv"):
    out = {}
    for r in read_csv(os.path.join(DATA, "results", fn)):
        d = {k: v for k, v in r.items() if k not in ("name", "value", "unit") and v}
        out.setdefault(r["name"], {})[frozenset(d.items())] = _num(r["value"])
    return out


def results():
    return read_results("ledger.csv")


def get(table, name, **kw):
    return table[name][frozenset(kw.items())]


# ------------------------------------------------------------------ 獨立重算（不用計算器）
def independent(case="base", ecase="base", override=None, asof=None):  # noqa: C901
    """照六格直接重算一組（機隊情境 case, 引擎情境 ecase）。
    override：{(name, frozenset(dims)): value}，供敏感度與「必須成立什麼」試算；
    另可用 ("_scale_tok", K()) 把每 GW 產出整體乘一個倍數、("_scale_gw", K()) 把機隊 GW 整體乘一個倍數。"""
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
    frac = v("atlanta_gb200_frac")
    split = {s: (frac if s == "fw_atlanta_gb200" else (1 - frac if s == "fw_atlanta_gb300" else 1.0)) for s in sites}
    tracked = [s for s in sites if s != "untracked_legacy"]
    end25 = sum(v("epoch_it_mw_end2025", site=s) * v("openai_share", site=s, case=case) * split[s] for s in tracked)
    untracked = v("friar_gw_2025end") * 1000 - end25
    if asof is None:
        site_mw = {s: (untracked if s == "untracked_legacy" else
                       v("epoch_it_mw_avg", site=s, year=Y) * v("openai_share", site=s, case=case) * split[s]) for s in sites}
    else:  # 同時點對照（v0.3）：Epoch 時點 MW；未追蹤舊機隊不變
        site_mw = {s: (untracked if s == "untracked_legacy" else
                       v("epoch_it_mw_pt", site=s, asof=asof) * v("openai_share", site=s, case=case) * split[s]) for s in sites}
    gscale = ov.get(("_scale_gw", K()), 1.0)
    gw = {c: gscale * sum(site_mw[s] * v("site_chip", site=s, chip=c) for s in sites) / 1000 for c in chips}
    gw_total = sum(gw.values())
    modeled = [c for c in chips if v("has_output_model", chip=c) > 0]
    gw_modeled = sum(gw[c] for c in modeled)
    share = {"serve_paid": v("paid_share"), "serve_free": v("free_share"), "internal": v("internal_share"),
             "idle": v("idle_share")}
    share["research"] = 1 - sum(share.values())
    mix = {l: v("level_mix", level=l) for l in levels}
    tscale = ov.get(("_scale_tok", K()), 1.0)
    blend = {}
    for c in modeled:
        ok = {l: v("tok_ok", chip=c, level=l) > 0 for l in levels}
        tot = sum(mix[l] for l in levels if ok[l])
        blend[c] = 1 / sum(mix[l] / tot / (tscale * v("tok_gw_year", ecase=ecase, chip=c, level=l)) for l in levels if ok[l])
    h, a = v("h_peak_reserve"), v("a_load_ratio")
    serve = share["serve_paid"] + share["serve_free"]
    ideal_serve = sum(gw[c] * serve * blend[c] for c in modeled)
    ideal_paid = sum(gw[c] * share["serve_paid"] * blend[c] for c in modeled)
    theory_paid, theory_serve = ideal_paid * (1 - h), ideal_serve * (1 - h)
    actual_paid, actual_serve = theory_paid * a, theory_serve * a
    ch = v("cache_hit")
    price = {}
    for l in levels:
        isl, osl = v("ref_isl", level=l), v("ref_osl", level=l)
        price[l] = (isl * (1 - ch) * v("price_in", level=l) + isl * ch * v("price_cache_read", level=l)
                    + osl * v("price_out", level=l)) / (isl + osl)
    rev = 0.0
    for c in modeled:
        ok = {l: v("tok_ok", chip=c, level=l) > 0 for l in levels}
        tot = sum(mix[l] for l in levels if ok[l])
        paid_c = gw[c] * share["serve_paid"] * blend[c] * (1 - h) * a
        rev += paid_c * sum(mix[l] / tot * price[l] for l in levels if ok[l]) / 1e6
    claims = {k: v("rev_runrate", claim=k) for k, _ in D["claim"]}
    api = v("api_tok_per_min") * 60 * 24 * 365 / 1e6
    return dict(case=case, ecase=ecase, untracked_mw=untracked, site_mw=site_mw, gw=gw, gw_total=gw_total,
                gw_modeled=gw_modeled, gw_modeled_share=gw_modeled / gw_total, share=share, blend=blend,
                gw_paid=gw_total * share["serve_paid"],
                ideal_paid=ideal_paid, ideal_serve=ideal_serve, theory_paid=theory_paid, theory_serve=theory_serve,
                actual_paid=actual_paid, actual_serve=actual_serve, price=price, revenue=rev,
                ratio={k: c / rev for k, c in claims.items()}, claims=claims,
                api_floor=api, ratio_api=api / actual_paid)


# ------------------------------------------------------------------ 敏感度（一次一項）
def _renorm(T, name, dimname, key, val, extra=None):
    D = dims()
    extra = extra or {}
    keys = [k for k, _ in D[dimname]]
    base = {k: float(T[name][K(**{dimname: k}, **extra)]["value"]) for k in keys}
    rest = sum(x for k, x in base.items() if k != key)
    return {(name, K(**{dimname: k}, **extra)): (val if k == key else x * (1 - val) / rest) for k, x in base.items()}


def sensitivity_specs():
    """[(id, 說明, 標記, {low: override, high: override})]；機隊情境與引擎情境另列。"""
    T = inputs_table()
    D = dims()
    out = []
    for n, lab in [("h_peak_reserve", "尖峰預留餘裕 h_peak_reserve"), ("a_load_ratio", "時間平均負載比 a_load_ratio"),
                   ("cache_hit", "快取命中率 cache_hit")]:
        r = T[n][K()]
        out.append((n, lab, r["tag"], {e: {(n, K()): float(r[e])} for e in ("low", "high")}))
    r = T["atlanta_gb200_frac"][K()]
    out.append(("atlanta_gb200_frac", "Fairwater Atlanta 的 GB200 比例", r["tag"],
                {e: {("atlanta_gb200_frac", K()): float(r[e])} for e in ("low", "high")}))
    for n, lab in [("paid_share", "付費服務占比 paid_share"), ("free_share", "免費服務占比 free_share"),
                   ("internal_share", "內部使用占比 internal_share"), ("idle_share", "閒置與預留占比 idle_share")]:
        r = T[n][K()]
        out.append((n, f"{lab}（研究為餘數）", r["tag"], {e: {(n, K()): float(r[e])} for e in ("low", "high")}))
    for l, llab in D["level"]:
        r = T["level_mix"][K(level=l)]
        out.append((f"level_mix:{l}", f"等級 token 占比：{llab}（其餘按比例調整）", r["tag"],
                    {e: _renorm(T, "level_mix", "level", l, float(r[e])) for e in ("low", "high")}))
    # Goodyear、Osmium 若為 H100（工作單 v0.2 第 4 項）：low＝現行（其他），high＝改為 H100
    h100 = {}
    for s in ("goodyear", "osmium"):
        for c, _ in D["chip"]:
            h100[("site_chip", K(site=s, chip=c))] = 1.0 if c == "H100" else 0.0
    # 1.9 GW 若是設施口徑（v0.3，核對 C3）：low＝現行（當成 IT），high＝÷ PUE
    fr = float(T["friar_gw_2025end"][K()]["value"])
    pue = float(T["pue_if_facility"][K()]["value"])
    out.append(("friar_facility", f"1.9 GW 若是設施口徑（÷ PUE {pue:g}；現行：當成 IT）", "Analogy",
                {"low": {}, "high": {("friar_gw_2025end", K()): fr / pue}}))
    out.append(("goodyear_osmium_h100", "Goodyear、Osmium 若為 H100（現行：其他，缺產出模型）", "Derived",
                {"low": {}, "high": h100}))
    return out


def sensitivity_rows():
    """[(id, label, tag, side, 獨立重算結果)]；基準機隊、基準引擎，一次只改一項。"""
    rows = []
    for e in CASES:
        rows.append(("fleet_case", "機隊情境（OpenAI 站點占比）", "Assumed", e, independent(e, "base")))
    for e in CASES:
        rows.append(("eng_case", "引擎產出情境（Tokenomics 解碼效率與每層延遲）", "Derived", e, independent("base", e)))
    for sid, lab, tg, sides in sensitivity_specs():  # noqa: B007
        for side, ovr in sides.items():
            rows.append((sid, lab, tg, side, independent("base", "base", ovr)))
    return rows


def write_aux_results():
    """寫 results/ledger_sens.csv（由獨立重算產生）。"""
    p1 = os.path.join(DATA, "results", "ledger_sens.csv")
    with open(p1, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow(["id", "label_zh", "tag", "side", "revenue_list_basis", "actual_tok_paid_total", "gw_modeled", "research_share"])
        for sid, lab, tg, side, x in sensitivity_rows():
            w.writerow([sid, lab, tg, side, repr(x["revenue"]), repr(x["actual_paid"]), repr(x["gw_modeled"]),
                        repr(x["share"]["research"])])
    return p1
