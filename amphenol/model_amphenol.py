# Amphenol（APH）個股模型 v0.2：計算程式（算式只寫一次，同時產生數值與 Excel 公式）。
# 金額：十億美元（US$B）；每股：美元；股數：十億股（2026-09 一拆二後）。曆年制（FY2027＝2027 日曆年）。
# 輸入：data/inputs/in.csv（一個輸入一列）；歷史：data/facts_amphenol.csv。本檔不含任何價格、規格、效率或比例參數。
# 用法：from model_qualcomm import Model；m = Model()；m.run(overrides) 回傳全部推導量（X 物件，.v 為數值）。
import csv, os, statistics

HERE = os.path.dirname(os.path.abspath(__file__))
YA = [2023, 2024, 2025]                # 實績（2026 為前三季實績＋第四季指引）
YF = list(range(2027, 2033))           # 預估（明確期 FY2027–FY2032）
SC = "ABC"


class X:
    """一個數：v＝數值；expr()＝Excel 公式文字（不含等號）。放進儲存格後 ref 改為該格位址，之後的公式改引用它。"""
    __slots__ = ("v", "op", "args", "ref", "nm")

    def __init__(self, v, op="c", args=(), nm=None):
        self.v, self.op, self.args, self.ref, self.nm = v, op, args, None, nm

    def f(self):
        return self.ref if self.ref else self.expr()

    def expr(self):
        o, a = self.op, self.args
        if o == "c":
            return repr(float(self.v)) if not isinstance(self.v, str) else '"' + self.v + '"'
        if o == "in":
            return self.nm
        if o == "neg":
            return f"(-{a[0].f()})"
        if o in "+-*/^":
            return f"({a[0].f()}{o}{a[1].f()})"
        if o == "fn":
            return f"{self.nm}(" + ",".join(x.f() for x in a) + ")"
        if o == "tmpl":
            return self.nm.format(*[x.f() for x in a])
        raise ValueError(o)

    def __add__(s, o): o = w(o); return X(s.v + o.v, "+", (s, o))
    def __radd__(s, o): return w(o) + s
    def __sub__(s, o): o = w(o); return X(s.v - o.v, "-", (s, o))
    def __rsub__(s, o): return w(o) - s
    def __mul__(s, o): o = w(o); return X(s.v * o.v, "*", (s, o))
    def __rmul__(s, o): return w(o) * s
    def __truediv__(s, o): o = w(o); return X(s.v / o.v, "/", (s, o))
    def __rtruediv__(s, o): return w(o) / s
    def __pow__(s, o): o = w(o); return X(s.v ** o.v, "^", (s, o))
    def __neg__(s): return X(-s.v, "neg", (s,))


def w(x):
    return x if isinstance(x, X) else X(float(x))


def MAX(*a): a = [w(x) for x in a]; return X(max(x.v for x in a), "fn", a, "MAX")
def MIN(*a): a = [w(x) for x in a]; return X(min(x.v for x in a), "fn", a, "MIN")
def MEDIAN(*a): a = [w(x) for x in a]; return X(statistics.median([x.v for x in a]), "fn", a, "MEDIAN")
def SUM(*a): a = [w(x) for x in a]; return X(sum(x.v for x in a), "fn", a, "SUM")


def rating(up):
    """常設評等規則：上檔 >50% 強力買進、>25% 買進、下檔 >50% 強力放空、>25% 放空，其餘中立。"""
    return "強力買進" if up > 0.5 else "買進" if up > 0.25 else "中立" if up >= -0.25 else "放空" if up >= -0.5 else "強力放空"


def RATING(up, gate):
    """評等＋收支關卡（情境 B 收支合計 < 0 且評等為買進以上 → 收支不足）。"""
    r = rating(up.v)
    v = "收支不足" if (gate.v < 0 and r in ("買進", "強力買進")) else r
    t = ('IF(AND({1}<0,{0}>0.25),"收支不足",IF({0}>0.5,"強力買進",IF({0}>0.25,"買進",IF({0}>=-0.25,"中立",IF({0}>=-0.5,"放空","強力放空")))))')
    return X(v, "tmpl", (up, gate), t)


# 每週換價（tools/weekly_px；2026-12-21 接入，同 qualcomm/model_qualcomm.py）：現價與同業前瞻 P/E 隨 markets/prices/closes_latest.csv 的最新收盤換算。
# in.csv 的值是建置當日（px 列的 date）的收盤口徑；最新收盤日不晚於該日時不動任何值（建置結果與接入前逐位相同）。
# 換算法同 tools/weekly_px（px1113、px1120）：現價＝最新收盤；前瞻 P/E＝原值 × 最新收盤 ÷ 建置日收盤（共識 EPS 不變）。
# 建置日收盤讀 in.csv px 列 source 欄所指的收盤檔（同一天同代號），不寫死。
PX_SYM = {"px": "APH", "pe_own": "APH", "pe_tel": "TEL", "pe_glw": "GLW", "pe_crdo": "CRDO", "pe_lotes": "3533.TW"}
ROOT = os.path.dirname(HERE)


def _weekly_px(rows):
    by = {r["name"]: r for r in rows}
    d0 = by["px"]["date"]
    lat = os.environ.get("WEEKLY_PX_FILE", os.path.join(ROOT, "markets", "prices", "closes_latest.csv"))
    if not os.path.exists(lat):
        return rows
    L = {r["symbol"]: (float(r["close"]), r["date"]) for r in csv.DictReader(open(lat, encoding="utf-8"))}
    if L.get("APH", (0, d0))[1] <= d0:
        return rows
    ref_f = os.path.join(ROOT, by["px"]["source"].split("（")[0])
    R = {r["symbol"]: float(r["close"]) for r in csv.DictReader(open(ref_f, encoding="utf-8-sig")) if r["date"] == d0}
    sp = os.path.join(ROOT, "markets", "prices", "splits_since_anchor.csv")
    splits = {r["symbol"] for r in csv.DictReader(open(sp, encoding="utf-8"))} if os.path.exists(sp) else set()
    for k, sym in PX_SYM.items():
        if sym in splits:
            raise RuntimeError(f"{sym} 在錨點日後有股票分割，需人工處理（tools/weekly_px/README.md「股票分割」）")
        if sym not in L or sym not in R:
            raise RuntimeError(f"每週換價：{sym} 缺最新收盤或 {d0} 收盤（{lat}、{ref_f}）")
        c, d = L[sym]
        r = by[k]
        v0 = float(r["value"])
        r["value"] = repr(c if k == "px" else v0 * c / R[sym])
        r["date"] = d
        r["source"] = f"{r['source']}〔每週換價：換至 {d} 收盤 {c:g}（{d0} 收盤 {R[sym]:g}{'' if k == 'px' else f'；原值 {v0:g} × 收盤比'}）〕"
        if k == "px":
            r["note_zh"] = r["note_zh"].replace(d0, d)
    return rows


def load_inputs(path=None):
    rows = list(csv.DictReader(open(path or os.path.join(HERE, "data", "inputs", "in.csv"), encoding="utf-8")))
    return _weekly_px(rows) if path is None else rows


def load_facts(path=None):
    F = {}
    for r in csv.DictReader(open(path or os.path.join(HERE, "data", "facts_amphenol.csv"), encoding="utf-8")):
        F[(r["name"], int(r["fy"]))] = float(r["value"])
    return F




MK = ["nai", "def", "air", "ind", "auto", "mob", "comm"]          # 非 AI 終端市場（nai＝非 AI 的 IT datacom）
MKF = {"it": "m_it", "def": "m_def", "air": "m_air", "ind": "m_ind", "auto": "m_auto", "mob": "m_mob", "comm": "m_comm"}


class Model:
    def __init__(self, in_path=None, facts_path=None):
        self.rows = load_inputs(in_path)
        self.F = load_facts(facts_path)
        self.base = {r["name"]: float(r["value"]) for r in self.rows}

    def run(self, ov=None, extra=None):
        """ov：{輸入名: 新值}（敏感度用）；extra：特殊設定（ai_k AI 營收倍數向量、cy_k IT 資本支出倍數向量、rev_k／m_add 反解用、wacc_fix、peer_set）。"""
        ov = ov or {}; ex = extra or {}
        I = {k: X(ov.get(k, v), "in", (), k) for k, v in self.base.items()}
        F = self.F
        H = {n: {y: X(F[(n, y)]) for y in range(2023, 2027) if (n, y) in F} for n in {k[0] for k in F}}
        O = {"I": I, "H": H, "S": {}}
        # 市場：日曆年 AI IT 資本支出（Siliconomics 部署 GW × 每 GW IT 資本支出），CY2030 起用 mkt_g30
        cy = {y: I[f"gw_{y}"] * I[f"cgw_{y}"] for y in range(2026, 2030)}
        for y in range(2030, 2033):
            cy[y] = cy[y - 1] * (1 + I["mkt_g30"])
        if "cy_k" in ex:
            cy = {y: (cy[y] * ex["cy_k"][y] if y in ex["cy_k"] else cy[y]) for y in cy}
        O["cy"] = cy
        cuint = {y: I[f"cuint_{min(y, 2029)}"] for y in range(2026, 2033)}
        O["cuint"] = cuint
        # 2026 錨點：前三季實績＋第四季指引；終端市場＝2025 占比 × 公司全年成長說法，再按營收指引縮放
        rev26 = H["rev"][2026] + I["q4_rev"]
        raw = {m: H["rev"][2025] * H[MKF[m]][2025] * I[f"g26_{m}"] for m in MKF}
        k26 = rev26 / SUM(*raw.values())
        m26 = {m: raw[m] * k26 for m in MKF}
        it26 = m26["it"]; ai26 = I["ai_sh26"] * it26
        cu26 = I["cu_mix26"] * ai26; oth26 = ai26 - cu26
        shcu = cu26 / (cy[2026] * cuint[2026]); othr = oth26 / cy[2026]
        O.update(rev26=rev26, k26=k26, m26=m26, it26=it26, ai26=ai26, cu26=cu26, oth26=oth26, shcu=shcu, othr=othr)
        eba26 = H["ebit_adj"][2026] + I["q4_rev"] * I["q4_opm"]
        O["eba26"] = eba26
        KEYS = ("cu", "oth", "ai", "acq", "rev", "rev_g", "nonai", "ai_sh", "cush", "cpo", "othk", "cuint", "ebit_adj", "opm_adj", "ebit", "opm", "iexp", "oinc", "ebt", "tax", "nci", "ni",
                "ni_adj", "sh", "eps", "eps_adj", "dps", "div", "da", "cx", "dnwc", "nopat", "fcff", "gate") + tuple(MK)
        for s in SC:
            g = lambda k: I[f"{k}_{s}"]
            R = {k: {} for k in KEYS}
            R["cu"][2026], R["oth"][2026], R["ai"][2026] = cu26, oth26, ai26
            for mm in MK:
                R[mm][2026] = (it26 - ai26) if mm == "nai" else m26[mm]
            R["acq"][2026] = w(0.0)
            R["rev"][2026] = rev26; R["ebit_adj"][2026] = eba26; R["opm_adj"][2026] = eba26 / rev26
            R["nonai"][2026] = rev26 - ai26; R["ai_sh"][2026] = ai26 / rev26
            R["sh"][2026] = I["sh_v"]
            R["eps_adj"][2026] = H["eps_adj"][2026] + I["q4_eps"]
            R["eps"][2026] = H["eps"][2026] + I["q4_eps_g"]
            R["cuint"][2026] = cuint[2026]
            for y in YF:
                t = "27" if y == 2027 else "28" if y == 2028 else "29"
                R["cush"][y] = g(f"cush{t}"); R["cpo"][y] = g(f"cpo{t}"); R["othk"][y] = g(f"oth{t}")
                R["cuint"][y] = cuint[y] * R["cpo"][y]
                R["cu"][y] = cy[y] * R["cuint"][y] * shcu * R["cush"][y]
                R["oth"][y] = cy[y] * othr * R["othk"][y]
                ai = R["cu"][y] + R["oth"][y]
                if "ai_k" in ex:
                    ai = ai * ex["ai_k"][y]
                R["ai"][y] = ai
                for mm in MK:
                    R[mm][y] = R[mm][y - 1] * (1 + (g(f"g27_{mm}") if y == 2027 else g(f"glt_{mm}")))
                R["acq"][y] = I["acq_27"] if y == 2027 else R["acq"][y - 1] * (1 + I["acq_g"])
                rev = R["ai"][y] + SUM(*[R[mm][y] for mm in MK]) + R["acq"][y]
                if "rev_k" in ex:
                    rev = rev * ex["rev_k"]
                R["rev"][y] = rev
                R["rev_g"][y] = rev / R["rev"][y - 1] - 1
                R["nonai"][y] = rev - R["ai"][y]; R["ai_sh"][y] = R["ai"][y] / rev
                eb = R["ebit_adj"][y - 1] + g("im") * (R["rev"][y] - R["rev"][y - 1])
                R["ebit_adj"][y] = eb
                R["opm_adj"][y] = eb / rev
                e2 = eb - I["acqc"]
                if "m_add" in ex:
                    e2 = e2 + ex["m_add"] * rev
                R["ebit"][y] = e2
                R["opm"][y] = e2 / rev
                R["iexp"][y], R["oinc"][y] = I["int_exp"], I["oinc"]
                R["ebt"][y] = R["ebit"][y] - R["iexp"][y] + R["oinc"][y]
                R["tax"][y] = MAX(0, R["ebt"][y]) * I["tax_r"]
                R["nci"][y] = (R["ebt"][y] - R["tax"][y]) * I["nci_r"]
                R["ni"][y] = R["ebt"][y] - R["tax"][y] - R["nci"][y]
                R["ni_adj"][y] = (R["ebit_adj"][y] - R["iexp"][y] + R["oinc"][y]) * (1 - I["tax_r"]) * (1 - I["nci_r"])
                R["sh"][y] = R["sh"][y - 1] * (1 - I["bb_r"])
                R["eps"][y] = R["ni"][y] / R["sh"][y]
                R["eps_adj"][y] = R["ni_adj"][y] / R["sh"][y]
                R["dps"][y] = I["dps_27"] if y == 2027 else R["dps"][y - 1] * (1 + I["dps_g"])
                R["div"][y] = R["dps"][y] * R["sh"][y]
                R["da"][y] = I["da_r"] * rev
                R["cx"][y] = I["cx_r"] * rev
                R["dnwc"][y] = I["nwc_r"] * (R["rev"][y] - R["rev"][y - 1])
                R["nopat"][y] = R["ebit"][y] - MAX(0, R["ebit"][y]) * I["tax_r"]
                R["fcff"][y] = R["nopat"][y] + R["da"][y] - R["cx"][y] - R["dnwc"][y]
                R["gate"][y] = R["fcff"][y] - (R["iexp"][y] - R["oinc"][y]) * (1 - I["tax_r"]) - R["div"][y]
            O["S"][s] = R
        # 2026 收支（前三季實績：營業現金流 − 資本支出 − 股利；第四季：自由現金流估計 − 股利）
        O["gate26"] = H["cfo"][2026] - H["capex"][2026] - H["divp"][2026] + I["stub_fcf"] - I["stub_div"]
        O["gateB"] = O["gate26"] + SUM(*[O["S"]["B"]["gate"][y] for y in range(2027, 2031)])
        self._val(O, I, ex)
        return O

    def _val(self, O, I, ex):
        V = O["V"] = {}
        V["E"] = I["px"] * I["sh_v"]; V["D"] = I["debt_v"] + I["lease_v"]
        V["beta_de"] = V["D"] / V["E"]
        V["beta"] = (I["beta_u"] + I["beta_adj"]) * (1 + (1 - I["tax_w"]) * V["beta_de"])
        V["ke"] = I["rf"] + V["beta"] * I["erp"]
        V["wE"] = V["E"] / (V["E"] + V["D"])
        V["kdat"] = I["kd"] * (1 - I["tax_w"])
        V["wacc"] = V["wE"] * V["ke"] + (1 - V["wE"]) * V["kdat"] + I["wacc_adj"]
        if "wacc_fix" in ex:
            V["wacc"] = w(ex["wacc_fix"])
        V["g"] = MIN(I["g_cap"], I["rf"]) + I["g_adj"]
        V["ronic"] = V["wacc"] + I["ronic_sp"]
        V["nc"] = I["cash_v"] - I["debt_v"] - I["lease_v"] - I["nci_v"] - I["acq_pend"]
        O["tau"] = {y: w((y - 2027) + 0.5) for y in YF}
        # 同業法時點：股價日＋12 個月起算的未來 12 個月（按天數；每週換價自動更新）
        import datetime as _dt
        t0 = _dt.date.fromisoformat(next(r["date"] for r in self.rows if r["name"] == "px")) + _dt.timedelta(days=365)
        k0 = min(1.0, max(0.0, (_dt.date(t0.year, 12, 31) - t0).days / 365))
        W3 = [(t0.year, k0), (t0.year + 1, 1 - k0)]
        V["tgt_date"] = t0.isoformat(); V["w27"], V["w28"], V["w29"] = (dict(W3).get(y, 0.0) for y in (2027, 2028, 2029))
        D = V["S"] = {}
        for s in SC:
            R = O["S"][s]; d = D[s] = {}
            d["df"] = {y: 1 / (1 + V["wacc"]) ** O["tau"][y] for y in YF}
            d["pv"] = {y: R["fcff"][y] * d["df"][y] for y in YF}
            d["pv_sum"] = SUM(*d["pv"].values())
            d["tv"] = R["nopat"][2032] * (1 + V["g"]) * (1 - V["g"] / V["ronic"]) / (V["wacc"] - V["g"])
            d["pv_tv"] = d["tv"] / (1 + V["wacc"]) ** 6
            d["ev"] = d["pv_sum"] + d["pv_tv"]
            d["nc_vd"] = V["nc"] + I["stub_fcf"] - I["stub_div"]
            d["ps_vd"] = (d["ev"] + d["nc_vd"]) / I["sh_v"]
            d["ps12"] = d["ps_vd"] * (1 + V["ke"]) ** I["t_tgt"] - I["dps_tgt"]
            d["tvsh"] = d["pv_tv"] / d["ev"]
            d["feps"] = SUM(*[R["eps_adj"][y] * w(k) for y, k in W3 if k > 0])
            d["ebitda33"] = R["ebit"][2032] * (1 + V["g"]) + R["da"][2032] * (1 + V["g"])
        W = [I["tp_wA"], I["tp_wB"], I["tp_wC"]]
        V["dcf_tp"] = SUM(*[W[i] * D[s]["ps12"] for i, s in enumerate(SC)])
        PE = ["pe_tel", "pe_glw", "pe_crdo", "pe_lotes"]
        V["peer_med"] = MEDIAN(*[I[k] for k in (ex.get("peer_set") or PE)])
        V["feps"] = SUM(*[W[i] * D[s]["feps"] for i, s in enumerate(SC)])
        V["comp"] = V["peer_med"] * V["feps"]
        V["rm"] = w(1.0)                       # 本公司不在 tools/data/fwd_mult_hist.csv：不做相對倍數調整（係數 1）
        V["comp_adj"] = V["comp"] * V["rm"]
        V["tp"] = I["tp_w_dcf"] * V["dcf_tp"] + (1 - I["tp_w_dcf"]) * V["comp_adj"]
        V["up"] = V["tp"] / I["px"] - 1
        V["up_comp"] = V["comp"] / I["px"] - 1
        V["rate"] = RATING(V["up"], O["gateB"])
        V["W"] = W

    def ps_vd_B(self, ov=None, **extra):
        return self.run(ov, extra)["V"]["S"]["B"]["ps_vd"].v

    def solve(self, fn, lo, hi, target, n=80):
        flo = fn(lo) - target
        for _ in range(n):
            mid = (lo + hi) / 2; fm = fn(mid) - target
            if (fm > 0) == (flo > 0):
                lo, flo = mid, fm
            else:
                hi = mid
        return (lo + hi) / 2

    def reverse(self, ov=None):
        px = (ov or {}).get("px", self.base["px"])
        O = self.run(ov)
        i_w = self.solve(lambda x: self.ps_vd_B(ov, wacc_fix=x), 0.0355, 0.30, px)
        i_m = self.solve(lambda x: self.ps_vd_B(ov, m_add=x), -0.5, 0.8, px)
        i_k = self.solve(lambda x: self.ps_vd_B(ov, rev_k=x), 0.2, 5.0, px)
        R, d = O["S"]["B"], O["V"]["S"]["B"]
        num = sum(d["df"][y].v * R["ebit"][y].v for y in YF)
        den = sum(d["df"][y].v * R["rev"][y].v for y in YF)
        mm = num / den
        ev_req = px * self.base["sh_v"] - d["nc_vd"].v
        return dict(i_wacc=i_w, i_madd=i_m, i_margin=mm + i_m, mm=mm, i_revk=i_k, ev_k=ev_req / d["ev"].v, ev_req=ev_req)


if __name__ == "__main__":
    m = Model(); O = m.run(); V = O["V"]
    print("rev26", O["rev26"].v, "k26", O["k26"].v, "it26", O["it26"].v, "ai26", O["ai26"].v, "shcu", O["shcu"].v, "othr", O["othr"].v, "eba26", O["eba26"].v)
    print("cy", [round(O["cy"][y].v, 1) for y in range(2026, 2033)])
    for s in SC:
        R = O["S"][s]
        print(s, "rev", [round(R["rev"][y].v, 2) for y in [2026] + YF], "ai", [round(R["ai"][y].v, 2) for y in [2026] + YF])
        print("  eps_adj", [round(R["eps_adj"][y].v, 3) for y in [2026] + YF], "opm", [round(R["opm_adj"][y].v, 3) for y in [2026] + YF])
        print("  fcff", [round(R["fcff"][y].v, 2) for y in YF], "ps12", round(V["S"][s]["ps12"].v, 2), "tvsh", round(V["S"][s]["tvsh"].v, 2))
    print("wacc", V["wacc"].v, "ke", V["ke"].v, "beta", V["beta"].v, "g", V["g"].v)
    print("dcf", V["dcf_tp"].v, "peer", V["peer_med"].v, "feps", V["feps"].v, "comp", V["comp"].v)
    print("tp", V["tp"].v, "up", V["up"].v, V["rate"].v, "gate", O["gateB"].v)
    print(m.reverse())
