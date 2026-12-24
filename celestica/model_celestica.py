# Celestica（CLS）個股模型 v0.2：計算程式（算式只寫一次，同時產生數值與 Excel 公式）。
# 金額：十億美元（US$B）；每股：美元；股數：十億股。曆年制（FY2027＝2027 日曆年）。
# 輸入：data/inputs/in.csv（一個輸入一列）；歷史：data/facts_celestica.csv。本檔不含任何價格、規格、效率或比例參數。
# 用法：from model_celestica import Model；m = Model()；m.run(overrides) 回傳全部推導量（X 物件，.v 為數值）。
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


# 每週換價（同 amphenol/model_amphenol.py）：現價與同業前瞻 P/E 隨 markets/prices/closes_latest.csv 的最新收盤換算。
# in.csv 的值是建置當日（px 列的 date）的收盤口徑；最新收盤日不晚於該日時不動任何值。
# 換算法同 tools/weekly_px：現價＝最新收盤；前瞻 P/E＝原值 × 最新收盤 ÷ 建置日收盤（共識 EPS 不變）。
PX_SYM = {"px": "CLS", "pe_own": "CLS", "pe_flex": "FLEX", "pe_jbl": "JBL", "pe_hh": "2317.TW", "pe_qci": "2382.TW", "pe_wiw": "6669.TW", "pe_acc": "2345.TW"}
ROOT = os.path.dirname(HERE)
PX_REF = os.path.join("markets", "prices", "closes_frozen_20261219.csv")   # 建置日（2026-12-18）收盤：六個代號都在這一檔


def _weekly_px(rows):
    by = {r["name"]: r for r in rows}
    d0 = by["px"]["date"]
    lat = os.environ.get("WEEKLY_PX_FILE", os.path.join(ROOT, "markets", "prices", "closes_latest.csv"))
    if not os.path.exists(lat):
        return rows
    L = {r["symbol"]: (float(r["close"]), r["date"]) for r in csv.DictReader(open(lat, encoding="utf-8"))}
    if L.get("CLS", (0, d0))[1] <= d0:
        return rows
    R = {r["symbol"]: float(r["close"]) for r in csv.DictReader(open(os.path.join(ROOT, PX_REF), encoding="utf-8-sig")) if r["date"] == d0}
    for k, sym in PX_SYM.items():
        if sym not in L or sym not in R:
            raise RuntimeError(f"每週換價：{sym} 缺最新收盤或 {d0} 收盤")
        c, d = L[sym]
        r = by[k]
        v0 = float(r["value"])
        r["value"] = repr(c if k == "px" else v0 * c / R[sym])
        r["date"] = d
        r["source"] = f"{r['source']}〔每週換價：換至 {d} 收盤 {c:g}（{d0} 收盤 {R[sym]:g}{'' if k == 'px' else f'；原值 {v0:g} × 收盤比'}）〕"
        if k == "px":
            r["note_zh"] = r["note_zh"].replace(d0, d)
    return rows


def _upstream(rows):
    """上游值一律讀現行 Siliconomics 快照、記憶體市場（情境顆數係數）與網通模型成品；in.csv 的同名列只作紀錄，上游更新時以上游為準並改寫出處版本。"""
    import glob, re, sys
    import openpyxl
    for q in ("siliconomics", os.path.join("markets", "memory")):
        sys.path.insert(0, os.path.join(ROOT, q))
    import reader as SIL
    import market as MEM
    nw = max(glob.glob(os.path.join(ROOT, "markets", "network", "dist", "*AI網通市場模型_v*.xlsx")))
    M = openpyxl.load_workbook(nw, data_only=True)["Mkt"]
    U = {"it_tpu": SIL.NAMES["SIF_it_TPU"], "it_asic": SIL.NAMES["SIF_it_ASIC"]}
    for i, y in enumerate(range(2026, 2030)):
        U[f"aic_{y}"] = SIL.NAMES["SIF_AIITCapex_Base"][i]
        U[f"u_tpu_{y}"] = SIL.NAMES["SIF_UnitsPlat_tpu"][i + 1]; U[f"u_oth_{y}"] = SIL.NAMES["SIF_UnitsPlat_oth"][i + 1]
        U[f"ucoef_{y}"] = SIL.NAMES["SIF_UnitsCoef_Base"][i + 1]
        U[f"swint_{y}"] = M.cell(17, 3 + i).value / M.cell(27, 3 + i).value
    for s in SC:
        U[f"um28_{s}"], U[f"um29_{s}"] = MEM.SCEN_UNITS[s]
    by = {r["name"]: r for r in rows}
    for k, v in U.items():
        r = by[k]
        if abs(float(r["value"]) - v) > 1e-12 * max(1.0, abs(v)):
            r["value"] = repr(float(v))
        r["source"] = re.sub(r"siliconomics_snapshot_v[\d.]+\.json（Siliconomics v[\d.]+，[\d-]+）", f"{SIL.FILE}（Siliconomics {SIL.VERSION}）", r["source"])
        r["source"] = re.sub(r"dist/\S*AI網通市場模型_v[\d.]+\.xlsx", "dist/" + os.path.basename(nw), r["source"])
    return rows


def upstream_versions():
    import glob, re, sys
    sys.path.insert(0, os.path.join(ROOT, "siliconomics"))
    import reader as SIL
    nw = os.path.basename(max(glob.glob(os.path.join(ROOT, "markets", "network", "dist", "*AI網通市場模型_v*.xlsx"))))
    return dict(sil=SIL.VERSION, silf=SIL.FILE, nw=re.search(r"_(v[\d.]+)\.xlsx", nw)[1], nwf=nw)


def _ntm(rows):
    """同業法時點：目標時點＝股價日＋365 天，取其後 12 個月的 EPS；ntm_x＝目標時點距 2026 年底的年數（隨股價日自動推算）。"""
    import datetime as dt
    by = {r["name"]: r for r in rows}
    d = dt.date.fromisoformat(by["px"]["date"])
    by["ntm_x"]["value"] = repr((d + dt.timedelta(365) - dt.date(2026, 12, 31)).days / 365)
    by["ntm_x"]["date"] = d.isoformat()
    return rows


def load_inputs(path=None):
    rows = list(csv.DictReader(open(path or os.path.join(HERE, "data", "inputs", "in.csv"), encoding="utf-8")))
    return _ntm(_weekly_px(_upstream(rows))) if path is None else rows


def load_facts(path=None):
    F = {}
    for r in csv.DictReader(open(path or os.path.join(HERE, "data", "facts_celestica.csv"), encoding="utf-8")):
        F[(r["name"], int(r["fy"]))] = float(r["value"])
    return F


SEG = ["nai", "noth", "cai", "stor", "ats"]     # AI 交換器、Networking 其他、AI 運算平台、儲存、ATS
PE = ["pe_flex", "pe_jbl", "pe_hh", "pe_qci", "pe_wiw", "pe_acc"]


class Model:
    def __init__(self, in_path=None, facts_path=None):
        self.rows = load_inputs(in_path)
        self.F = load_facts(facts_path)
        self.base = {r["name"]: float(r["value"]) for r in self.rows}
        # 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py 設 SIL_COORD_ALT＝1）：wta_<yy> 改為 Siliconomics 另一側讀數比值（只在對帳中年份；其他年份＝1）
        if os.environ.get("SIL_COORD_ALT") == "1":
            import sys as _s
            _s.path.insert(0, os.path.join(ROOT, "siliconomics"))
            import reader as SIL
            for y in (2027, 2028, 2029):
                self.base[f"wta_{y % 100}"] = float(SIL.WTA[y])

    def run(self, ov=None, extra=None):
        """ov：{輸入名: 新值}；extra：ai_k（AI 營收倍數向量）、cy_k（AI IT 資本支出倍數）、as_k（ASIC 系統市場倍數）、rev_k／m_add（反解用）、wacc_fix、peer_set、rm_off。"""
        ov = ov or {}; ex = extra or {}
        I = {k: X(ov.get(k, v), "in", (), k) for k, v in self.base.items()}
        F = self.F
        H = {n: {y: X(F[(n, y)]) for y in range(2023, 2027) if (n, y) in F} for n in {k[0] for k in F}}
        O = {"I": I, "H": H, "S": {}}
        # 市場：AI IT 資本支出（Siliconomics）；AI 交換器市場＝AI IT 資本支出 × 交換器強度（網通模型）；
        # ASIC 系統市場＝（TPU 顆數 × 每顆 IT 資本支出＋其他 ASIC 顆數 × 每顆 IT 資本支出）× 基準顆數係數（百萬顆 × 千美元＝十億美元）
        cy = {y: I[f"aic_{y}"] for y in range(2026, 2030)}
        asm = {y: (I[f"u_tpu_{y}"] * I["it_tpu"] + I[f"u_oth_{y}"] * I["it_asic"]) * I[f"ucoef_{y}"] for y in range(2026, 2030)}
        for y in range(2030, 2033):
            cy[y] = cy[y - 1] * (1 + I["mkt_g30"]); asm[y] = asm[y - 1] * (1 + I["mkt_g30"])
        if "cy_k" in ex:
            cy = {y: (cy[y] * ex["cy_k"][y] if y in ex["cy_k"] else cy[y]) for y in cy}
        if "as_k" in ex:
            asm = {y: (asm[y] * ex["as_k"][y] if y in ex["as_k"] else asm[y]) for y in asm}
        swm = {y: cy[y] * I[f"swint_{min(y, 2029)}"] for y in cy}
        O.update(cy=cy, asm=asm, swm=swm)
        # 三層協調 C4 兩讀數：情境 B、C 的產業量（AI IT 資本支出、ASIC 系統市場）CY2027 起 × wta_<yy>（現行讀數＝1；CY2030 起 × wta_29）；
        # 情境 A 不縮放；2026 年校準份額讀未縮放值（tools/coord/README.md 固定規格）
        # v0.2：三個情境的 2028、2029 年產業量各用自己的顆數係數（um28_s／um29_s，與台積電、智邦、Arista 等下游同一組：A 原始顆數、B Siliconomics 基準、C 保守）。
        # 上游基準的 AI IT 資本支出（ASIC 與交換器兩個市場的共同底數）已含情境 B 係數，所以情境量＝基準量 × um_s ÷ ucoef；CY2030 起沿 CY2029 的比值。
        # 前版三情境共用情境 B 係數，樂觀情境的市場也先打折（口徑錯誤）。
        cyS, asmS, swmS = {}, {}, {}
        for s in SC:
            c_, a_ = dict(cy), dict(asm)
            for y in range(2028, 2033):
                t2 = "28" if y == 2028 else "29"
                k_ = I[f"um{t2}_{s}"] / I[f"ucoef_20{t2}"]
                c_[y] = cy[y] * k_; a_[y] = asm[y] * k_
            if s != "A":
                for y in range(2027, 2033):   # CY2030 起沿 CY2029 的係數（不改延伸期年增）
                    c_[y] = c_[y] * I[f"wta_{min(y, 2029) % 100}"]; a_[y] = a_[y] * I[f"wta_{min(y, 2029) % 100}"]
            if "asic_uc" in ex:   # 敏感度：ASIC 系統市場改用非 NVIDIA 平台自己的顆數係數（產業總電力不變，交換器市場不變）；樂觀不變、保守依同比例
                for y in range(2028, 2033):
                    a_[y] = a_[y] * (1.0 if s == "A" else ex["asic_uc"][min(y, 2029)] / I[f"ucoef_{min(y, 2029)}"])
            if s == "A" and ex.get("sw_disc_A"):   # 敏感度：樂觀情境只有 ASIC 市場不打折，交換器市場仍用基準
                c_ = dict(cy)
            cyS[s], asmS[s] = c_, a_
            swmS[s] = {y: c_[y] * I[f"swint_{min(y, 2029)}"] for y in c_}
        O.update(cyS=cyS, asmS=asmS, swmS=swmS)
        # 2026 錨點：前三季實績＋第四季指引；三塊＝公司說的全年金額，再按營收縮放
        rev26 = H["rev"][2026] + I["q4_rev"]
        raw = {"net": I["co_net26"], "cs": I["co_cs26"], "ats": I["co_ats26"]}
        k26 = rev26 / SUM(*raw.values())
        m26 = {k: v * k26 for k, v in raw.items()}
        nai26 = m26["net"] * I["ai_net26"]; cai26 = m26["cs"] * I["ai_cs26"]
        sh_sw = nai26 / swm[2026]; sh_as = cai26 / asm[2026]
        eba26 = H["ebit_adj"][2026] + I["q4_rev"] * I["q4_opm"]
        O.update(rev26=rev26, k26=k26, m26=m26, nai26=nai26, cai26=cai26, sh_sw=sh_sw, sh_as=sh_as, eba26=eba26)
        KEYS = ("nai", "noth", "cai", "stor", "ats", "net", "cs", "ccs", "ai", "ai_sh", "rev", "rev_g", "swk", "cpk", "shsw", "shas", "mccs", "mats",
                "ebit_adj", "opm_adj", "ebit", "opm", "nfin", "ebt", "tax", "ni", "ni_adj", "sh", "eps", "eps_adj", "da", "cx", "dnwc", "nopat", "fcff", "gate")
        for s in SC:
            g = lambda k: I[f"{k}_{s}"]
            R = {k: {} for k in KEYS}
            R["nai"][2026], R["noth"][2026] = nai26, m26["net"] - nai26
            R["cai"][2026], R["stor"][2026] = cai26, m26["cs"] - cai26
            R["ats"][2026] = m26["ats"]; R["net"][2026] = m26["net"]; R["cs"][2026] = m26["cs"]
            R["ccs"][2026] = m26["net"] + m26["cs"]; R["ai"][2026] = nai26 + cai26
            R["rev"][2026] = rev26; R["ai_sh"][2026] = R["ai"][2026] / rev26
            R["shsw"][2026] = sh_sw; R["shas"][2026] = sh_as
            R["ebit_adj"][2026] = eba26; R["opm_adj"][2026] = eba26 / rev26
            R["sh"][2026] = I["sh_v"]
            R["eps_adj"][2026] = H["eps_adj"][2026] + I["q4_eps"]
            R["eps"][2026] = H["eps"][2026] + I["q4_eps_g"]
            for y in YF:
                t = "27" if y == 2027 else "28" if y == 2028 else "29"
                R["swk"][y] = g(f"swk{t}"); R["cpk"][y] = g(f"cpk{t}")
                R["shsw"][y] = sh_sw * R["swk"][y]; R["shas"][y] = sh_as * R["cpk"][y]
                nai = swmS[s][y] * R["shsw"][y]; cai = asmS[s][y] * R["shas"][y]
                if "ai_k" in ex:
                    nai = nai * ex["ai_k"][y]; cai = cai * ex["ai_k"][y]
                R["nai"][y], R["cai"][y] = nai, cai
                R["noth"][y] = R["noth"][y - 1] * (1 + g("gno"))
                R["stor"][y] = R["stor"][y - 1] * (1 + g("gst"))
                R["ats"][y] = R["ats"][y - 1] * (1 + (g("g27_ats") if y == 2027 else g("glt_ats")))
                R["net"][y] = R["nai"][y] + R["noth"][y]; R["cs"][y] = R["cai"][y] + R["stor"][y]
                ccs = R["net"][y] + R["cs"][y]; ats = R["ats"][y]
                if "rev_k" in ex:
                    ccs = ccs * ex["rev_k"]; ats = ats * ex["rev_k"]
                R["ccs"][y] = ccs
                rev = ccs + ats
                R["rev"][y] = rev; R["rev_g"][y] = rev / R["rev"][y - 1] - 1
                R["ai"][y] = R["nai"][y] + R["cai"][y]; R["ai_sh"][y] = R["ai"][y] / rev
                R["mccs"][y] = g(f"mccs{t}"); R["mats"][y] = g("mats")
                eb = ccs * R["mccs"][y] + ats * R["mats"][y]
                R["ebit_adj"][y] = eb; R["opm_adj"][y] = eb / rev
                e2 = eb - I["sbc_r"] * rev - I["amort"] - I["restr"]
                if "m_add" in ex:
                    e2 = e2 + ex["m_add"] * rev
                R["ebit"][y] = e2; R["opm"][y] = e2 / rev
                R["nfin"][y] = I["nfin"]
                R["ebt"][y] = R["ebit"][y] - R["nfin"][y]
                R["tax"][y] = MAX(0, R["ebt"][y]) * I["tax_r"]
                R["ni"][y] = R["ebt"][y] - R["tax"][y]
                R["ni_adj"][y] = (R["ebit_adj"][y] - R["nfin"][y]) * (1 - I["tax_r"])
                R["sh"][y] = R["sh"][y - 1] * (1 - I["bb_r"])
                R["eps"][y] = R["ni"][y] / R["sh"][y]
                R["eps_adj"][y] = R["ni_adj"][y] / R["sh"][y]
                R["da"][y] = I["da_r"] * rev
                R["cx"][y] = I["cx_27"] if y == 2027 else I["cx_r"] * rev
                R["dnwc"][y] = I["nwc_r"] * (R["rev"][y] - R["rev"][y - 1])
                R["nopat"][y] = R["ebit"][y] - MAX(0, R["ebit"][y]) * I["tax_r"]
                R["fcff"][y] = R["nopat"][y] + R["da"][y] - R["cx"][y] - R["dnwc"][y]
                R["gate"][y] = R["fcff"][y] - R["nfin"][y] * (1 - I["tax_r"])
            O["S"][s] = R
        # 2026 收支（前三季實績：營業現金流 − 資本支出；第四季：自由現金流指引差額；不配息）
        O["gate26"] = H["cfo"][2026] - H["capex"][2026] + I["stub_fcf"]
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
        V["nc"] = I["cash_v"] - I["debt_v"] - I["lease_v"]
        O["tau"] = {y: w((y - 2027) + 0.5) for y in YF}
        D = V["S"] = {}
        for s in SC:
            R = O["S"][s]; d = D[s] = {}
            d["df"] = {y: 1 / (1 + V["wacc"]) ** O["tau"][y] for y in YF}
            d["pv"] = {y: R["fcff"][y] * d["df"][y] for y in YF}
            d["pv_sum"] = SUM(*d["pv"].values())
            d["tv"] = R["nopat"][2032] * (1 + V["g"]) * (1 - V["g"] / V["ronic"]) / (V["wacc"] - V["g"])
            d["pv_tv"] = d["tv"] / (1 + V["wacc"]) ** 6
            d["ev"] = d["pv_sum"] + d["pv_tv"]
            d["nc_vd"] = V["nc"] + I["stub_fcf"]
            d["ps_vd"] = (d["ev"] + d["nc_vd"]) / I["sh_v"]
            d["ps12"] = d["ps_vd"] * (1 + V["ke"]) ** I["t_tgt"]
            d["tvsh"] = d["pv_tv"] / d["ev"]
            n_ = int(I["ntm_x"].v); fr_ = I["ntm_x"] - n_   # 目標時點起算未來 12 個月：兩個曆年依天數加權
            d["feps"] = R["eps_adj"][2027 + n_] * (1 - fr_) + R["eps_adj"][2028 + n_] * fr_
            d["ebitda33"] = R["ebit"][2032] * (1 + V["g"]) + R["da"][2032] * (1 + V["g"])
        W = [I["tp_wA"], I["tp_wB"], I["tp_wC"]]
        V["dcf_tp"] = SUM(*[W[i] * D[s]["ps12"] for i, s in enumerate(SC)])
        ps = ex.get("peer_set") or PE
        V["peer_med"] = MEDIAN(*[I[k] for k in ps])
        V["feps"] = SUM(*[W[i] * D[s]["feps"] for i, s in enumerate(SC)])
        V["comp"] = V["peer_med"] * V["feps"]
        hk = [k.replace("pe_", "h10_") for k in ps if k.replace("pe_", "h10_") in I]
        V["h10_peer"] = MEDIAN(*[I[k] for k in hk]) if hk else I["h10_own"]
        V["rm_raw"] = I["h10_own"] / V["h10_peer"]
        V["rm"] = MIN(I["rm_hi"], MAX(I["rm_lo"], V["rm_raw"]))
        if ex.get("rm_off"):
            V["rm"] = w(1.0)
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
        i_w = self.solve(lambda x: self.ps_vd_B(ov, wacc_fix=x), 0.0305, 0.30, px)
        i_m = self.solve(lambda x: self.ps_vd_B(ov, m_add=x), -0.3, 0.5, px)
        i_k = self.solve(lambda x: self.ps_vd_B(ov, rev_k=x), 0.2, 5.0, px)
        R, d = O["S"]["B"], O["V"]["S"]["B"]
        num = sum(d["df"][y].v * R["ebit"][y].v for y in YF)
        den = sum(d["df"][y].v * R["rev"][y].v for y in YF)
        mm = num / den
        ev_req = px * self.base["sh_v"] - d["nc_vd"].v
        return dict(i_wacc=i_w, i_madd=i_m, i_margin=mm + i_m, mm=mm, i_revk=i_k, ev_k=ev_req / d["ev"].v, ev_req=ev_req)


if __name__ == "__main__":
    m = Model(); O = m.run(); V = O["V"]
    print("rev26", O["rev26"].v, "k26", O["k26"].v, "sh_sw", O["sh_sw"].v, "sh_as", O["sh_as"].v, "eba26", O["eba26"].v)
    print("cy", [round(O["cy"][y].v, 1) for y in range(2026, 2033)]); print("asm", [round(O["asm"][y].v, 1) for y in range(2026, 2033)]); print("swm", [round(O["swm"][y].v, 1) for y in range(2026, 2033)])
    for s in SC:
        R = O["S"][s]
        print(s, "rev", [round(R["rev"][y].v, 2) for y in [2026] + YF], "ai", [round(R["ai"][y].v, 2) for y in [2026] + YF])
        print("  eps_adj", [round(R["eps_adj"][y].v, 2) for y in [2026] + YF], "opm", [round(R["opm_adj"][y].v, 4) for y in [2026] + YF])
        print("  fcff", [round(R["fcff"][y].v, 2) for y in YF], "ps12", round(V["S"][s]["ps12"].v, 2), "tvsh", round(V["S"][s]["tvsh"].v, 2))
    print("wacc", V["wacc"].v, "ke", V["ke"].v, "beta", V["beta"].v, "g", V["g"].v)
    print("dcf", V["dcf_tp"].v, "peer", V["peer_med"].v, "feps", V["feps"].v, "comp", V["comp"].v, "rm", V["rm"].v, "adj", V["comp_adj"].v)
    print("tp", V["tp"].v, "up", V["up"].v, V["rate"].v, "gate", O["gateB"].v)
    print(m.reverse())
