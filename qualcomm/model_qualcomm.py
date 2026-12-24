# Qualcomm（QCOM）個股模型 v0.2：計算程式（算式只寫一次，同時產生數值與 Excel 公式）。
# 金額：十億美元（US$B）；每股：美元；股數：十億股。會計年度到 9 月底（FY2027＝2026-09-28～2027-09-26）。
# 輸入：data/inputs/in.csv（一個輸入一列）；歷史：data/facts_qualcomm.csv。本檔不含任何價格、規格、效率或比例參數（每週換價的代號對照 PX_SYM 只是名稱）。
# 用法：from model_qualcomm import Model；m = Model()；m.run(overrides) 回傳全部推導量（X 物件，.v 為數值）。
import csv, datetime, json, os, statistics

HERE = os.path.dirname(os.path.abspath(__file__))
YA = [2023, 2024, 2025, 2026]          # 實績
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


# 每週換價（tools/weekly_px；2026-12-21 接入）：現價與同業前瞻 P/E 隨 markets/prices/closes_latest.csv 的最新收盤換算。
# in.csv 的值是建置當日（px 列的 date）的收盤口徑；最新收盤日不晚於該日時不動任何值（建置結果與接入前逐位相同）。
# 換算法同 tools/weekly_px（px1113、px1120）：現價＝最新收盤；前瞻 P/E＝原值 × 最新收盤 ÷ 建置日收盤（共識 EPS 不變）。
# 建置日收盤讀 in.csv px 列 source 欄所指的收盤檔（同一天同代號），不寫死。
PEER_SET = ("pe_mtk", "pe_nxpi", "pe_avgo")   # v0.2 基準同業：聯發科、NXP、Broadcom（理由見 README「同業」）；Arm、AMD 只列對照
PX_SYM = {"px": "QCOM", "pe_own": "QCOM", "pe_mtk": "2454.TW", "pe_arm": "ARM", "pe_nxpi": "NXPI", "pe_avgo": "AVGO", "pe_amd": "AMD"}
ROOT = os.path.dirname(HERE)


def excel_serial(d):
    """YYYY-MM-DD → Excel 日期序號（目標時點由股價日自動推算用）。"""
    return (datetime.date.fromisoformat(d) - datetime.date(1899, 12, 30)).days


def snapshot():
    """Siliconomics 現行快照（CURRENT_SNAPSHOT 指向的檔，不寫死版本）：回傳（版本字串, 具名值）。"""
    d = os.path.join(ROOT, "siliconomics", "data")
    f = open(os.path.join(d, "CURRENT_SNAPSHOT"), encoding="utf-8").read().strip().split("/")[-1]
    f = f if f.endswith(".json") else f"siliconomics_snapshot_{f if f.startswith('v') else 'v' + f}.json"
    return f.split("snapshot_")[1][:-5], json.load(open(os.path.join(d, f), encoding="utf-8"))["names"]


def _weekly_px(rows):
    by = {r["name"]: r for r in rows}
    d0 = by["px"]["date"]
    lat = os.environ.get("WEEKLY_PX_FILE", os.path.join(ROOT, "markets", "prices", "closes_latest.csv"))
    if not os.path.exists(lat):
        return rows
    L = {r["symbol"]: (float(r["close"]), r["date"]) for r in csv.DictReader(open(lat, encoding="utf-8"))}
    if L.get("QCOM", (0, d0))[1] <= d0:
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
    by["px_date"]["value"] = repr(float(excel_serial(L["QCOM"][1]))); by["px_date"]["date"] = L["QCOM"][1]
    return rows


def load_inputs(path=None):
    rows = list(csv.DictReader(open(path or os.path.join(HERE, "data", "inputs", "in.csv"), encoding="utf-8")))
    return _weekly_px(rows) if path is None else rows


def load_facts(path=None):
    F = {}
    for r in csv.DictReader(open(path or os.path.join(HERE, "data", "facts_qualcomm.csv"), encoding="utf-8")):
        F[(r["name"], int(r["fy"]))] = float(r["value"])
    return F


class Model:
    def __init__(self, in_path=None, facts_path=None):
        self.rows = load_inputs(in_path)
        self.F = load_facts(facts_path)
        self.base = {r["name"]: float(r["value"]) for r in self.rows}

    def run(self, ov=None, extra=None):
        """ov：{輸入名: 新值}（敏感度用）；extra：特殊設定（dc_k 資料中心營收倍數向量、rev_k／m_add 反解用、wacc_fix）。"""
        ov = ov or {}; ex = extra or {}
        I = {k: X(ov.get(k, v), "in", (), k) for k, v in self.base.items()}
        F = self.F
        fx = lambda n, y: X(F[(n, y)])          # 歷史事實（寫進 Hist 頁的值；PL 頁引用 Hist 格）
        H = {n: {y: fx(n, y) for y in range(2022, 2027) if (n, y) in F} for n in {k[0] for k in F}}
        O = {"I": I, "H": H, "S": {}}
        # 市場：日曆年 AI IT 資本支出（Siliconomics 部署 GW × 每 GW IT 資本支出），延伸期用 mkt_g30
        cy = {y: I[f"gw_{y}"] * I[f"cgw_{y}"] for y in range(2026, 2030)}
        for y in range(2030, 2033):
            cy[y] = cy[y - 1] * (1 + I["mkt_g30"])
        mk = {y: 0.25 * cy[y - 1] + 0.75 * cy[y] for y in YF}     # 會計年度（10 月起）＝前一日曆年 1/4＋當年 3/4
        O["cy"], O["mk"] = cy, mk
        # 評價股數＝稀釋股數＋Amazon 認股權證（含未歸屬；庫藏股法：股價高於履約價才稀釋）
        O["sh_amzn"] = I["amzn_w"] * MAX(0, 1 - I["amzn_k"] / I["px"])
        O["sh_val"] = I["sh_v"] + O["sh_amzn"]
        O["bbp"] = I["px"] * I["bb_px"]                            # 買回均價
        # FY2026 錨點（實績）
        hs26, ap26 = H["hs"][2026], I["ap_fy26"]
        opex26 = H["opex_ng"][2026]
        for s in SC:
            g = lambda k: I[f"{k}_{s}"]
            R = {k: {} for k in ("dc_s", "dc", "ap", "hsx", "hs", "au", "io", "qtl", "qctx", "rev", "gq", "gdc", "gp", "opx", "ebit_ng", "sbc", "amort", "ebit",
                                  "iinc", "iexp", "ebt", "tax", "ni", "ebt_ng", "ni_ng", "sh", "eps", "eps_ng", "dps", "div", "da", "cx", "dnwc", "nopat", "fcff", "gate", "bbcash", "bbk", "iss", "opm", "gm", "rev_g")}
            R["hsx"][2026] = hs26 - ap26; R["ap"][2026] = ap26; R["hs"][2026] = hs26
            R["au"][2026], R["io"][2026], R["qtl"][2026] = H["au"][2026], H["io"][2026], H["qtl"][2026]
            R["rev"][2026] = H["rev"][2026]; R["opx"][2026] = opex26; R["sh"][2026] = O["sh_val"]
            R["dc"][2026] = H["nonrep"][2026]
            for y in YF:
                yy = min(y, 2029)
                R["dc_s"][y] = g("dc_s27") if y == 2027 else g("dc_s28") if y == 2028 else g("dc_s29")
                dc = R["dc_s"][y] * mk[y]
                if "dc_k" in ex:
                    dc = dc * ex["dc_k"][y]
                R["dc"][y] = dc
                R["ap"][y] = ap26 * (g("ap_r27") if y == 2027 else g("ap_r28"))
                hg = g("hs_g27") if y == 2027 else g("hs_g28") if y == 2028 else g("hs_g29") if y == 2029 else g("hs_glt")
                R["hsx"][y] = R["hsx"][y - 1] * (1 + hg)
                R["hs"][y] = R["hsx"][y] + R["ap"][y]
                ag = g("au_g27") if y == 2027 else g("au_g28") if y == 2028 else g("au_g29") if y == 2029 else g("au_glt")
                R["au"][y] = R["au"][y - 1] * (1 + ag)
                ig = g("io_g27") if y == 2027 else g("io_g28") if y == 2028 else g("io_g29") if y == 2029 else g("io_glt")
                R["io"][y] = R["io"][y - 1] * (1 + ig)
                R["qtl"][y] = R["qtl"][y - 1] * (1 + g("qtl_g"))
                R["qctx"][y] = R["hs"][y] + R["au"][y] + R["io"][y]
                rev = R["qctx"][y] + R["dc"][y] + R["qtl"][y]
                if "rev_k" in ex:                      # 反向 DCF：營收倍數（只用於反解，不進主模型）
                    rev = rev * ex["rev_k"]
                R["rev"][y] = rev
                R["rev_g"][y] = R["rev"][y] / R["rev"][y - 1] - 1
                R["gq"][y] = g("gq27") if y == 2027 else g("gq28")
                R["gdc"][y] = I["gdc_27"] if y == 2027 else I["gdc_28"] if y == 2028 else g("gdc")
                gp = R["qctx"][y] * R["gq"][y] + R["dc"][y] * R["gdc"][y] + R["qtl"][y]
                if "rev_k" in ex:
                    gp = gp * ex["rev_k"]
                R["gp"][y] = gp
                R["gm"][y] = gp / R["rev"][y]
                if y == 2027:
                    R["opx"][y] = R["opx"][y - 1] * (1 + I["opx_g27"])
                else:
                    R["opx"][y] = R["opx"][y - 1] * (1 + MAX(I["opx_gmin"], I["phi"] * R["rev_g"][y]))
                if "rev_k" in ex and y == 2027:
                    R["opx"][y] = R["opx"][y] * ex["rev_k"]
                R["ebit_ng"][y] = R["gp"][y] - R["opx"][y]
                R["sbc"][y] = I["sbc_r"] * R["rev"][y]
                R["amort"][y] = I["amort"]
                eb = R["ebit_ng"][y] - R["sbc"][y] - R["amort"][y]
                if "m_add" in ex:                      # 反向 DCF：營業利益率加碼（只用於反解）
                    eb = eb + ex["m_add"] * R["rev"][y]
                R["ebit"][y] = eb
                R["opm"][y] = eb / R["rev"][y]
                R["iinc"][y], R["iexp"][y] = I["int_inc"], I["int_exp"]
                R["ebt"][y] = R["ebit"][y] + R["iinc"][y] - R["iexp"][y]
                R["tax"][y] = MAX(0, R["ebt"][y]) * I["tax_r"]
                R["ni"][y] = R["ebt"][y] - R["tax"][y]
                R["ebt_ng"][y] = R["ebit_ng"][y] + R["iinc"][y] - R["iexp"][y]
                R["ni_ng"][y] = R["ebt_ng"][y] * (1 - I["tax_ng"])
                R["dps"][y] = H["dps"][2026] * (1 + I["dps_g"]) ** (y - 2026)
                R["da"][y] = I["da_r"] * R["rev"][y]
                R["cx"][y] = I["cx_r"] * R["rev"][y]
                R["dnwc"][y] = I["nwc_r"] * (R["rev"][y] - R["rev"][y - 1])
                R["nopat"][y] = R["ebit"][y] - MAX(0, R["ebit"][y]) * I["tax_r"]
                R["fcff"][y] = R["nopat"][y] + R["da"][y] - R["cx"][y] - R["dnwc"][y]
                # 買回由自由現金流負擔：可用現金＝FCFF＋股票薪酬（不付現）− 稅後淨利息 − 股利（用前一年股數，避免循環）
                R["bbcash"][y] = R["fcff"][y] + R["sbc"][y] - (R["iexp"][y] - R["iinc"][y]) * (1 - I["tax_r"]) - R["dps"][y] * R["sh"][y - 1]
                R["bbk"][y] = I["bb_pay"] * MAX(0, R["bbcash"][y])
                R["iss"][y] = R["sbc"][y] / I["px"]                 # 股票薪酬發行股數（以現價計）
                if "bb_fix" in ex:                                  # 案例：不看現金，直接設每年淨減率
                    R["sh"][y] = R["sh"][y - 1] * (1 - ex["bb_fix"])
                else:
                    R["sh"][y] = R["sh"][y - 1] - R["bbk"][y] / O["bbp"] + R["iss"][y]
                R["eps"][y] = R["ni"][y] / R["sh"][y]
                R["eps_ng"][y] = R["ni_ng"][y] / R["sh"][y]
                R["div"][y] = R["dps"][y] * R["sh"][y]
                R["gate"][y] = R["fcff"][y] - (R["iexp"][y] - R["iinc"][y]) * (1 - I["tax_r"]) - R["div"][y]
            O["S"][s] = R
        # FY2026 收支（實績：營業現金流 − 資本支出 − 股利；營業現金流已扣利息）
        O["gate26"] = H["cfo"][2026] - H["capex"][2026] - H["div"][2026]
        O["gateB"] = O["gate26"] + SUM(*[O["S"]["B"]["gate"][y] for y in range(2027, 2031)])
        self._val(O, I, ex)
        return O

    def _val(self, O, I, ex):
        V = O["V"] = {}
        V["E"] = I["px"] * O["sh_val"]; V["D"] = I["debt_v"] + I["lease_v"]
        V["beta_de"] = V["D"] / V["E"]                                   # 市值負債權益比（重新加槓桿用；同 arm/ beta_de）
        V["beta"] = (I["beta_u"] + I["beta_adj"]) * (1 + (1 - I["tax_w"]) * V["beta_de"])   # Hamada 重新加槓桿（自算產業 β）
        V["ke"] = I["rf"] + V["beta"] * I["erp"]
        V["wE"] = V["E"] / (V["E"] + V["D"])
        V["kdat"] = I["kd"] * (1 - I["tax_w"])
        V["wacc"] = V["wE"] * V["ke"] + (1 - V["wE"]) * V["kdat"] + I["wacc_adj"]
        if "wacc_fix" in ex:
            V["wacc"] = w(ex["wacc_fix"])
        V["g"] = MIN(I["g_cap"], I["rf"]) + I["g_adj"]
        V["ronic"] = V["wacc"] + I["ronic_sp"]
        V["nc"] = I["cash_v"] + I["inv_v"] - I["debt_v"] - I["lease_v"]
        st = I["stub_frac"]
        O["tau"] = {y: ((1 - st) * 0.5 if y == 2027 else (1 - st) + (y - 2028) + 0.5) for y in YF}
        O["wt"] = {y: ((1 - st) if y == 2027 else w(1.0)) for y in YF}
        O["tau"] = {y: (O["tau"][y] if isinstance(O["tau"][y], X) else w(O["tau"][y])) for y in YF}
        tau_end = (1 - st) + 5
        # 同業法時點：目標時點＝股價日＋12 個月，再往後 12 個月；FY2028 剩餘天數占比＝w28（由股價日自動算）
        O["w28"] = MAX(0, MIN(1, (I["fy28_end"] - I["px_date"] - 365) / 365))
        D = V["S"] = {}
        for s in SC:
            R = O["S"][s]; d = D[s] = {}
            d["df"] = {y: 1 / (1 + V["wacc"]) ** O["tau"][y] for y in YF}
            d["pv"] = {y: O["wt"][y] * R["fcff"][y] * d["df"][y] for y in YF}
            d["pv_sum"] = SUM(*d["pv"].values())
            d["tv"] = R["nopat"][2032] * (1 + V["g"]) * (1 - V["g"] / V["ronic"]) / (V["wacc"] - V["g"])
            d["pv_tv"] = d["tv"] / (1 + V["wacc"]) ** tau_end
            d["ev"] = d["pv_sum"] + d["pv_tv"]
            d["stub"] = R["fcff"][2027] * st
            d["nc_vd"] = V["nc"] + d["stub"] - I["stub_div"]
            d["ps_vd"] = (d["ev"] + d["nc_vd"]) / O["sh_val"]
            d["ps12"] = d["ps_vd"] * (1 + V["ke"]) ** I["t_tgt"] - I["dps_tgt"]
            d["tvsh"] = d["pv_tv"] / d["ev"]
            d["feps"] = O["w28"] * R["eps_ng"][2028] + (1 - O["w28"]) * R["eps_ng"][2029]
            d["ebitda33"] = R["ebit"][2032] * (1 + V["g"]) + R["da"][2032] * (1 + V["g"])
        W = [I["tp_wA"], I["tp_wB"], I["tp_wC"]]
        V["dcf_tp"] = SUM(*[W[i] * D[s]["ps12"] for i, s in enumerate(SC)])
        ps = ex.get("peer_set", PEER_SET)
        V["peer_med"] = MEDIAN(*[I[k] for k in ps])
        V["feps"] = SUM(*[W[i] * D[s]["feps"] for i, s in enumerate(SC)])
        V["comp"] = V["peer_med"] * V["feps"]
        hk = [k.replace("pe_", "h10_") for k in ps if k.replace("pe_", "h10_") in I]   # 相對倍數調整用同一份名單（有 10 年資料者）
        V["h10_peer"] = MEDIAN(*[I[k] for k in hk])
        V["rm_raw"] = I["h10_own"] / V["h10_peer"]
        V["rm"] = MIN(I["rm_hi"], MAX(I["rm_lo"], V["rm_raw"]))
        if ex.get("rm_off"):
            V["rm"] = w(1.0)
        if ex.get("own_mult"):                 # 案例：目標倍數直接用高通自己的倍數（十年中位數或現況）
            V["rm"] = I[ex["own_mult"]] / V["peer_med"]
        V["comp_adj"] = V["comp"] * V["rm"]
        V["tp"] = I["tp_w_dcf"] * V["dcf_tp"] + (1 - I["tp_w_dcf"]) * V["comp_adj"]
        V["up"] = V["tp"] / I["px"] - 1
        V["up_comp"] = V["comp"] / I["px"] - 1
        V["rate"] = RATING(V["up"], O["gateB"])
        V["W"] = W

    # ── 反向 DCF（情境 B；求評價日每股價值＝現價）──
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
        num = sum(d["df"][y].v * O["wt"][y].v * R["ebit"][y].v for y in YF)
        den = sum(d["df"][y].v * O["wt"][y].v * R["rev"][y].v for y in YF)
        mm = num / den
        ev_req = px * O["sh_val"].v - d["nc_vd"].v
        return dict(i_wacc=i_w, i_madd=i_m, i_margin=mm + i_m, mm=mm, i_revk=i_k, ev_k=ev_req / d["ev"].v, ev_req=ev_req)


if __name__ == "__main__":
    m = Model(); O = m.run(); V = O["V"]
    for s in SC:
        R = O["S"][s]
        print(s, "rev", [round(R["rev"][y].v, 2) for y in YF], "dc", [round(R["dc"][y].v, 2) for y in YF])
        print("  eps_ng", [round(R["eps_ng"][y].v, 2) for y in YF], "eps", [round(R["eps"][y].v, 2) for y in YF], "opm", [round(R["opm"][y].v, 3) for y in YF])
        print("  fcff", [round(R["fcff"][y].v, 2) for y in YF], "ps12", round(V["S"][s]["ps12"].v, 2), "tvsh", round(V["S"][s]["tvsh"].v, 2))
    print("wacc", V["wacc"].v, "ke", V["ke"].v, "g", V["g"].v)
    print("dcf", V["dcf_tp"].v, "peer", V["peer_med"].v, "feps", V["feps"].v, "rm", V["rm"].v, "comp", V["comp"].v, "adj", V["comp_adj"].v)
    print("tp", V["tp"].v, "up", V["up"].v, V["rate"].v, "gate", O["gateB"].v)
    print(m.reverse())
