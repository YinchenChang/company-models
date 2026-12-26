"""硬體個股（同一種模型結構：In／PL／Val／DCF／RevDCF／Coord／Recon／Sens／Hist）的共用產生元件。
依「工作表 A 欄標籤」找儲存格，所以各檔列號不同也能共用。每個數字仍經 reg() 登錄來源格。
每檔個股另寫一支小程式：提供命題、專屬圖表、橫幅與重點觀察，其餘（估值、敏感度、反向 DCF、損益、對帳、資料狀態）由這裡產生。"""
import datetime, re, sys
import lib
from stocklib import *

SC = ["樂觀（A）", "基準（B）", "保守（C）"]
rspan = lambda r: f'<span style="color:{RCOL[r]};font-weight:650">{r}</span>'
DATE = re.compile(r"(\d{4}-\d{2}-\d{2})")


class M:
    """一檔個股的讀取器與共用數字。"""

    def __init__(self, P, relglob, unit="元", munit="十億元"):
        self.P, self.unit, self.munit = P, unit, munit
        self.wb = wb = WB(P, relglob)
        self.idx = {}
        for (sh, ce), v in wb.cells.items():
            mm = re.match(r"([A-Z]+)(\d+)", ce)
            self.idx.setdefault(sh, {}).setdefault(int(mm.group(2)), {})[mm.group(1)] = v
        hr = next((j for j in sorted(self.idx["PL"]) if j < 9 and str(self.idx["PL"][j].get("A", "")).strip().startswith("情境／項目")), None)
        hd = [str(self.idx["PL"][hr].get(c, "")).strip() for c in "CDEFG"] if hr else []
        ok_ = bool(hd) and re.search(r"FY(20\d\d)", hd[0])
        self.sy0 = int(re.search(r"FY(20\d\d)", hd[0]).group(1)) if ok_ else 2025
        self.yo = self.sy0 - 2025
        self.na = max(1, sum(1 for h in hd if re.match(r"FY20\d\dA", h))) if ok_ else 1
        self.fyfmt = False
        self._common()
        self.noadj = self.has("Val", "本公司 10 年中位數") and not isinstance(self.raw("Val", f"B{self.r('Val', '本公司 10 年中位數')}"), float)

    # ── 找列 ──
    def r(self, sheet, label, nth=0, exact=False, after=0, before=10 ** 9, col="A"):
        hits = []
        for i in sorted(self.idx[sheet]):
            if not (after < i < before):
                continue
            a = self.idx[sheet][i].get(col)
            if isinstance(a, str):
                s = a.strip()
                if (s == label) if exact else s.startswith(label):
                    hits.append(i)
        assert len(hits) > nth, (sheet, label, nth, hits)
        return hits[nth]

    def has(self, sheet, label, **kw):
        try:
            self.r(sheet, label, **kw)
            return True
        except AssertionError:
            return False

    def N(self, fig, label, sheet, cell):
        return self.wb.n(fig, label, sheet, cell)

    def S(self, fig, label, sheet, cell):
        return self.wb.s(fig, label, sheet, cell)

    def raw(self, sheet, cell):
        return self.wb.raw(sheet, cell)

    def calc(self, fig, label, v, how):
        return reg(self.P, fig, label, v, "本頁計算：" + how)

    def row_opt(self, fig, label, sheet, r, cols, names=None):
        return [(self.N(fig, f"{label} {names[i] if names else c}", sheet, f"{c}{r}") if isinstance(self.raw(sheet, f"{c}{r}"), float) else None) for i, c in enumerate(cols)]

    def yfix(self, t):
        """年份標示：無標記＝摘要欄位年（會計年度公司加位移並寫成 FY）；\u2061＝模型標的實際會計年度；\u2060＝日曆年；\u2062＝日曆年月份原樣保留（不加「日曆年」字樣）。"""
        if not self.fyfmt:
            return t.replace("\u2060", "").replace("\u2061", "").replace("\u2062", "")
        f = lambda y: f"FY{int(y) + self.yo}"
        t = re.sub(r"(?<![\dY–\u2060\u2061\u2062])(20[23]\d)–(20[23]\d) 年", lambda m: f"{f(m.group(1))}–{f(m.group(2))}", t)
        t = re.sub(r"(?<![\dY–\u2060\u2061\u2062])(20[23]\d)、(20[23]\d) 年", lambda m: f"{f(m.group(1))}、{f(m.group(2))}", t)
        t = re.sub(r"(?<![\dY–\u2060\u2061\u2062])(20[23]\d) 年", lambda m: f(m.group(1)), t)
        t = re.sub(r"(?<![\d–\u2060\u2061Y\u2062])(20[23]\d) ÷ (20[23]\d)", lambda m: f"{f(m.group(1))} ÷ {f(m.group(2))}", t)
        t = re.sub(r"(?<![\d–\u2060\u2061Y\u2062])(20[23]\d)→(20[23]\d)", lambda m: f"{f(m.group(1))}→{f(m.group(2))}", t)
        t = re.sub(r"\u2061(20\d\d)–(20\d\d) 年", r"FY\1–FY\2", t); t = re.sub(r"\u2061(20\d\d) 年", r"FY\1", t)
        t = re.sub(r" ?\u2060(20\d\d(?:–20\d\d)?) 年", r"日曆年 \1 年", t)
        t = re.sub(r"(FY20\d\d)(?=[\u4e00-\u9fff])", r"\1 ", t)
        return t.replace("\u2060", "").replace("\u2061", "").replace("\u2062", "")

    def row(self, fig, label, sheet, r, cols, names=None):
        return [self.N(fig, f"{label} {names[i] if names else c}", sheet, f"{c}{r}") for i, c in enumerate(cols)]

    # ── PL 區塊 ──
    def summ(self, fig, scen, label, cols="CDEFG"):
        """PL 上方摘要：scen＝A/B/C；回傳 FY2025..FY2029。"""
        top = self.r("PL", f"情境 {scen}", exact=True) if self.has("PL", f"情境 {scen}", exact=True) else self.r("PL", f"情境 {scen}（")
        nxt = min([j for j in self.idx["PL"] if j > top and isinstance(self.idx["PL"][j].get("A"), str) and self.idx["PL"][j]["A"].strip().startswith(("情境 ", "項目"))] + [top + 20])
        hi_ = max(top + getattr(self, "summ_span", 14), nxt)
        ng = getattr(self, "summ_ng", False) and self.has("PL", "non-GAAP " + label, after=top, before=hi_)
        r = self.r("PL", label if self.has("PL", label, after=top, before=hi_) and not ng else "non-GAAP " + label, after=top, before=hi_)
        y0 = self.sy0 + ord(cols[0]) - ord("C")
        return self.row(fig, f"{label}（情境 {scen}）", "PL", r, cols, [f"FY{y0 + i}" for i in range(len(cols))])

    def blk(self, fig, scen, label, cols="DEFG", nth=0):
        """PL 推導區塊（「情境 X：…」開頭）：回傳 FY2026..FY2029。"""
        t_ = lambda s: next(self.r("PL", f"情境 {s}{sep}") for sep in ("：", "（") if self.has("PL", f"情境 {s}{sep}"))
        top = t_(scen)
        end = min([t_(s) for s in "ABC" if t_(s) > top] + [top + 80])
        r = self.r("PL", label, after=top, before=end, nth=nth)
        y0 = 2026 if cols[0] == "D" else 2025
        return self.row(fig, f"{label}（情境 {scen}）", "PL", r, cols, [f"FY{y0 + i}" for i in range(len(cols))])

    # ── 共用數字 ──
    def _common(self):
        N, S, r, U = self.N, self.S, self.r, None
        i = r("In", "px", exact=True)
        self.px = N("橫幅", "現價", "In", f"E{i}")
        self.pd = 2 if (self.unit == "美元" and self.px < 100) else 0
        self.px_cell = f"In!E{i}"
        self.px_date = DATE.search(S("橫幅", "現價標籤", "In", f"B{i}")).group(1)
        i = r("Val", "目標價（DCF 與 Comparable 加權）", exact=True)
        self.tp = N("橫幅", "加權目標價", "Val", f"B{i}"); self.tp_cell = f"Val!B{i}"
        self.up = N("橫幅", "上檔空間", "Val", f"B{r('Val', '上檔空間：加權目標價')}")
        self.rate = S("橫幅", "投資建議", "Val", f"B{r('Val', '投資建議', exact=True)}")
        assert self.rate == rating(self.up), (self.rate, self.up)
        i = r("Val", "DCF 目標價（情境加權）"); self.tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{i}"); self.dcf_cell = f"Val!B{i}"
        self.tp_cadj = N("估值", "同業比較目標價（加歷史倍數調整）", "Val", f"B{r('Val', 'Comparable 目標價（相對倍數調整後）', exact=True) if self.has('Val', 'Comparable 目標價（相對倍數調整後）', exact=True) else r('Val', 'Comparable 目標價（市場主流同')}")
        i = r("Val", "Comparable 目標價", exact=True) if self.has("Val", "Comparable 目標價", exact=True) else r("Val", "Comparable 目標價（市場主流同業法）", exact=True); self.tp_craw = N("估值", "同業比較目標價（不調整）", "Val", f"B{i}"); self.craw_cell = f"Val!B{i}"
        i = r("Val", "市場共識目標價")
        self.tp_cons = N("估值", "市場共識目標價", "Val", f"B{i}")
        self.cons_txt = S("估值", "共識說明", "Val", f"E{i}")
        self.cons_nm = "單一券商目標價" if ("代替" in self.cons_txt or "未找到" in self.cons_txt) else "市場共識目標價"
        ds = DATE.findall(self.cons_txt)
        self.cons_date = ds[0] if ds else None
        i = r("In", "tp_w_dcf", exact=True); self.w_dcf = N("估值", "現金流折現權重", "In", f"E{i}"); self.wdcf_cell = f"In!E{i}"
        self.wS = [N("估值", f"情境權重 {s}", "In", f"E{r('In', k, exact=True)}") for s, k in zip(SC, ("tp_wA", "tp_wB", "tp_wC"))]
        i = r("Val", "DCF 情境價值推到 12 個月後"); self.dcfS = [N("估值", f"現金流折現 {s}", "Val", f"{c}{i}") for s, c in zip(SC, "BCD")]; self.dcfS_row = i
        self.wacc = N("估值", "折現率", "Val", f"B{r('Val', 'WACC', exact=True)}")
        self.g = N("估值", "永續成長率", "Val", f"B{r('Val', '永續成長率')}")
        self.rm = N("估值", "相對倍數調整係數", "Val", f"B{r('Val', '相對倍數調整係數', exact=True)}") if self.has("Val", "相對倍數調整係數", exact=True) else 1.0
        self.pb = (not self.has("Val", "同業前瞻 P/E 中位數")) or (self.has("Val", "同業前瞻 P/B 中位數") and self.r("Val", "同業前瞻 P/B 中位數") < self.r("Val", "同業前瞻 P/E 中位數"))
        self.mult, self.per, self.PX = ("股價淨值比", "每股淨值", "P/B") if self.pb else ("本益比", "每股盈餘", "P/E")
        self.ed = 0 if self.unit == "韓元" else 1
        self.pe_peer = N("估值", f"同業前瞻{self.mult}中位數", "Val", f"B{r('Val', f'同業前瞻 {self.PX} 中位數')}")
        self.eps_ntm = N("估值", f"12 個月後前瞻{self.per}（情境加權）", "Val", f"B{r('Val', '12 個月後的前瞻每股淨值' if self.pb else '12 個月後的前瞻 EPS')}")
        c = lambda lab: r("Coord", lab)
        self.noalt = not (self.has("Coord", "加權目標價（DCF 與 Comparable 加權）") or self.has("Coord", "加權目標價", exact=True))
        self.why_noalt = "這個模型沒有另一側讀數，量的換讀不適用"
        if self.noalt:
            self.tp_alt, self.alt_d, self.up_alt, self.alt_ratio, self.status = self.tp, 0.0, self.tp / self.px - 1, 1.0, "不適用"
            self.rate_alt = rating(self.up_alt)
        else:
            i = c("加權目標價（DCF 與 Comparable 加權）") if self.has("Coord", "加權目標價（DCF 與 Comparable 加權）") else r("Coord", "加權目標價", exact=True)
            self.tp_alt = N("對帳", "另一側讀數加權目標價", "Coord", f"C{i}"); self.alt_d = N("對帳", "另一側讀數相對現行", "Coord", f"D{i}")
            assert abs(self.raw("Coord", f"B{i}") - self.tp) < 1e-6
            self.up_alt = N("對帳", "另一側讀數上檔空間", "Coord", f"C{c('上檔空間（加權目標價')}")
            self.rate_alt = S("對帳", "另一側讀數投資建議", "Coord", f"C{c('投資建議（五級固定規則）')}")
            assert self.rate_alt == rating(self.up_alt)
            self.alt_ratio = N("對帳", "另一側讀數 ÷ 現行基準 CY2028", "Coord", f"D{c('另一側讀數 ÷ 現行基準')}")
            self.status = S("資料狀態", "另一側讀數快照狀態", "Coord", f"B{c('另一側讀數快照狀態')}")
        self.ver = re.search(r"_v([\d.]+)\.xlsx", self.wb.rel).group(0)[1:-5]
        px = self.px
        self.U = lambda v: v / px - 1
        # 評等邊界
        self.bounds = [("強力買進", 1.5), ("買進", 1.25), ("中立", 0.75), ("放空", 0.5)]
        ups = [(nm, k) for nm, k in self.bounds if k * px > self.tp]          # 往上的邊界
        dns = [(nm, k) for nm, k in self.bounds if k * px <= self.tp]         # 目前所在級距的下緣起
        self.up_b = None if not ups else (ups[-1][0], self.calc("橫幅", f"升一級（到{ups[-1][0]}）的目標價邊界", ups[-1][1] * px, f"{self.px_cell} × {ups[-1][1]}"))
        order = ["強力買進", "買進", "中立", "放空", "強力放空"]
        low_name = order[order.index(self.rate) + 1] if self.rate != "強力放空" else None
        self.dn_b = None if not dns else (low_name, self.calc("橫幅", f"降一級（到{low_name}）的目標價邊界", dns[0][1] * px, f"{self.px_cell} × {dns[0][1]}"))
        # 目標價參數敏感度表（絕對值）
        self.tpar = {}
        t0 = r("Sens", "目標價參數敏感度") if self.has("Sens", "目標價參數敏感度") else -100
        for j in range(t0 + 2, t0 + 20):
            a = self.idx["Sens"].get(j, {}).get("A")
            if not isinstance(a, str) or a.startswith("檢查"):
                break
            self.tpar[a.strip()] = j
        self.t0 = t0

    def wta_tp(self, fig="圖1"):
        """Sens「Wattonomics 錨定」案例的加權目標價（三情境都乘錨定係數）；沒有就回傳 None。"""
        S_ = self.idx["Sens"]
        s0 = next((i for i in sorted(S_) if str(S_[i].get("A", "")).startswith("Wattonomics 錨定（")), None)
        if s0 is None:
            return None
        for h in range(s0 + 1, s0 + 6):
            if str(S_.get(h, {}).get("A", "")).strip() in ("驅動", "案例"):
                col = next((c for c, v in S_[h].items() if isinstance(v, str) and v.strip() == "加權目標價"), None)
                if col is None:
                    return None
                for j in range(h + 1, h + 6):
                    if str(S_.get(j, {}).get("A", "")).startswith("Wattonomics 錨定") and isinstance(self.raw("Sens", f"{col}{j}"), float):
                        v_ = self.N(fig, "量：三情境都乘資料中心層錨定係數的加權目標價", "Sens", f"{col}{j}")
                        if getattr(self, "static_scale", None):   # 敏感度表是舊基準的靜態值：按變動率換到現行目標價
                            return self.calc(fig, "量：三情境都乘資料中心層錨定係數的加權目標價（按舊基準換算）", v_ * self.static_scale, f"Sens!{col}{j} × 現行目標價 ÷ 敏感度表舊基準")
                        return v_
        return None

    def tpar_val(self, fig, key, side, label):
        js = [v for k, v in self.tpar.items() if k.startswith(key)]
        if js:
            return self.N(fig, label, "Sens", f"{'C' if side == 'lo' else 'E'}{js[0]}")
        return self.tor_abs(fig, key, side, label)

    def tor_row(self, key):
        """「加權目標價相對基準」區塊中 A 欄含 key 的列號。"""
        h0 = self.r("Sens", "加權目標價相對基準")
        for j in range(h0 + 2, h0 + 200):
            a = self.idx["Sens"].get(j, {}).get("A")
            if not isinstance(a, str):
                break
            if key in a:
                return j
        return None

    def tor_abs(self, fig, key, side, label):
        """由相對基準換回目標價（本頁計算）。找不到回傳 None。"""
        j = self.tor_row(key)
        c = "B" if side == "lo" else "C"
        if j is None or not isinstance(self.raw("Sens", f"{c}{j}"), float):
            return None
        rel = self.N(fig, label + "（相對基準）", "Sens", f"{c}{j}")
        return self.calc(fig, label, self.tp * (1 + rel), f"{self.tp_cell} ×（1 ＋ Sens!{c}{j}）")

    # ── 圖 1：各讀法的目標價 ──
    def readings(self, extra=()):
        px, tp, U = self.px, self.tp, self.U
        K = "WACC" if (self.tpar or self.tor_row("折現率（WACC）") is None) else "折現率（WACC）"
        w_lo = self.tpar_val("圖1", K, "lo", "折現率低一個百分點的目標價"); w_hi = self.tpar_val("圖1", K, "hi", "折現率高一個百分點的目標價")
        usd = self.tpar_val("圖1", "美元口徑折現" if self.tpar else "美元口徑", "lo", "改用美元利率折現的目標價")
        norm = self.calc("圖1", "同業比較不加歷史倍數調整的加權目標價", self.w_dcf * self.tp_dcf + (1 - self.w_dcf) * self.tp_craw, f"{self.wdcf_cell} × {self.dcf_cell} ＋（1 − 權重）× {self.craw_cell}")
        self.tp_wta = self.wta_tp()
        cases = [("模型目標價（三情境加權）", tp), ("量：改用資料中心層讀數（基準、保守下修）", None if self.noalt else self.tp_alt), ("量：三個情境都乘資料中心層錨定係數", self.tp_wta)] + list(extra) + [("折現率低一個百分點", w_lo), ("折現率高一個百分點", w_hi), ("同業比較不加歷史倍數調整", norm), ("改用美元利率折現", usd)]
        cases = [(a, b) for a, b in cases if b is not None and not (self.noadj and a == "同業比較不加歷史倍數調整")]
        mx = getattr(self, "max_cases", 8)
        if len(cases) > mx:               # 超過 8 列（個股可放寬）時，先留會改變評等的讀法，再依原順序補滿
            fl = [i for i in range(1, len(cases)) if rating(U(cases[i][1])) != rating(U(tp))]
            keep = set([0] + (fl + [i for i in range(1, len(cases)) if i not in fl])[:mx - 1])
            cases = [cs for i, cs in enumerate(cases) if i in keep]
        ups = [self.calc("圖1", f"{nm} 上檔", U(v), f"目標價 ÷ {self.px_cell} − 1") for nm, v in cases]
        rates = [rating(u) for u in ups]
        self.cases, self.c_up, self.c_rate = cases, ups, rates
        self.w_lo, self.w_hi, self.usd, self.norm = w_lo, w_hi, usd, norm
        self.flips = [(nm, v, rt) for (nm, v), rt in zip(cases[1:], rates[1:]) if rt != self.rate]
        rows = [[esc(nm), fmt(v, 0), spct(u), rspan(rt)] for (nm, v), u, rt in zip(cases, ups, rates)]
        self.body1 = hbar_chart(cases, self.unit, colors=[RCOL[x] for x in rates], ref=(px, f"現價 {fmt(px, self.pd)}"), ml=300) + fold(table(["讀法", f"目標價（{self.unit}）", "相對現價", "照評等規則"], rows), "展開各讀法的目標價與評等")
        self.how1 = (f"每一列都是換掉該項輸入後的結果（多數取自模型的重算；「同業比較不加歷史倍數調整」是本頁用模型的未調整值、照同樣權重算出）（長條顏色＝該讀法的評等）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。"
                     f"「資料中心層讀數」＝把 ⁠2027–2029 年的產業部署量由 Siliconomics 基準換成 Wattonomics 換算值（⁠2028 年為基準的 {fmt(self.alt_ratio, 2)} 倍），只下修基準與保守情境，樂觀情境不變，其餘不動。" + ("「三個情境都乘錨定係數」是模型敏感度表的另一個案例：三個情境的量都乘 Wattonomics 錨定係數、情境權重不變。" if self.tp_wta else ""))
        self.src1 = f"{self.tp_cell}、{self.dcf_cell}、{self.craw_cell}；Coord 兩讀數目標價；Sens 目標價參數表與「加權目標價相對基準」表；{self.px_cell}、{self.wdcf_cell}。"

    def vol_sentence(self, tp_q=False):
        """量換低後的一句話（依數字產生）。tp_q＝問的是目標價差多少（不是評等會不會變）。"""
        same = self.rate_alt == self.rate
        if tp_q and not self.noalt:
            return (f"目標價少 {fmt(abs(self.tp - self.tp_alt), self.pd)} {self.unit}（{fmt(self.tp, self.pd)} → {fmt(self.tp_alt, self.pd)}，{spct(self.alt_d)}），上檔由 {spct(self.U(self.tp))} {'降' if self.tp_alt < self.tp else '升'}到 {spct(self.up_alt)}；"
                    f"評等{'不變，仍是' + self.rate if same else '由' + self.rate + '變成' + self.rate_alt}。")
        t = (f"{'不會變' if same else '會變'}：改用資料中心層較低的讀數，目標價 {fmt(self.tp, self.pd)} → {fmt(self.tp_alt, self.pd)} {self.unit}（{spct(self.alt_d)}），比現價{'高' if self.up_alt > 0 else '低'} {pct(abs(self.up_alt), 1)}，"
             f"{'仍是' if same else '由' + self.rate + '變成'}{self.rate_alt}。")
        if self.noalt:
            t = f"{self.why_noalt}。"
        if getattr(self, "tp_wta", None):
            rw = rating(self.U(self.tp_wta))
            t += f"三個情境都下修的讀法是 {fmt(self.tp_wta, 0)} {self.unit}（{spct(self.U(self.tp_wta))}），{'也是' if rw == self.rate else '變成'}{rw}。"
            if same and rw != self.rate:
                t = t.replace("不會變：", "看下修幾個情境：", 1)
        return t

    def boundary_sentence(self):
        parts = []
        if self.up_b:
            parts.append(f"往上到{self.up_b[0]}要 {fmt(self.up_b[1], self.pd)} {self.unit}（比現在的目標價多 {pct(self.up_b[1] / self.tp - 1, 1)}）")
        if self.dn_b:
            parts.append(f"往下到{self.dn_b[0]}是 {fmt(self.dn_b[1], self.pd)} {self.unit}（少 {pct(1 - self.dn_b[1] / self.tp, 1)}）")
        return "評等邊界：" + "；".join(parts) + "。"

    # ── 圖 1 的自動補充：目標價敏感度表中影響最大的營運面單項 ──
    VALKEYS = ("折現率", "股權風險", "永續", "資本支出", "每年資本支出", "營運資金", "淨現金", "終值", "DCF 終值", "美元口徑", "改用美元", "加權目標價中", "同業比較法", "產業部署", "WACC", "β", "ERP", "DCF 權重", "DCF 在加權", "情境權重", "有效稅率", "匯率", "營業外")

    def auto_extra(self, n=2):
        h0 = self.r("Sens", "加權目標價相對基準")
        cand = []
        for j in range(h0 + 2, h0 + 200):
            a = self.idx["Sens"].get(j, {}).get("A")
            if not isinstance(a, str):
                break
            if a.strip().startswith(self.VALKEYS):
                continue
            if a.strip().startswith(("最大變動", "快照", "核對", "註")):
                break
            for c, side in (("B", "低案"), ("C", "高案")):
                v = self.raw("Sens", f"{c}{j}")
                if isinstance(v, float) and abs(v) > 1e-9:
                    cand.append((abs(v), a.strip(), c, side, j))
        cand.sort(reverse=True)
        base_rt = rating(self.U(self.tp))
        top, seen0 = [], set()
        for it in cand:                  # 每項取影響較大的一側，共 n 項
            if it[1] not in seen0:
                seen0.add(it[1]); top.append(it)
            if len(top) == n:
                break
        more = [it for it in cand if it not in top and it[1] in seen0 and rating(self.U(self.tp * (1 + self.raw("Sens", f"{it[2]}{it[4]}")))) != base_rt]
        cand = top + more               # 同一項的另一側若會改變評等，也列出
        n = len(cand)
        out, seen = [], set()
        for _, a, c, side, j in cand:
            if (a, c) in seen:
                continue
            seen.add((a, c))
            nm = re.sub(r"（[^）]*）", "", a)
            parts = re.split(r"／", nm)
            lab = nm
            if len(parts) == 2:           # 「X 低／高」「X ×0.8／×1.2」：取該側設定
                pre = parts[0].rsplit(" ", 1)
                lab = (parts[0] if c == "B" else ((pre[0] + " " if len(pre) == 2 else "") + parts[1])).strip()
                if len(lab) < 4 or lab in ("低", "高"):
                    lab = nm.strip() + ("（低案）" if c == "B" else "（高案）")
            if " 對 " in nm:              # 「X 低值 對 高值」：低案取前者、高案取後者
                lo_s, hi_s = nm.rsplit(" 對 ", 1)
                pre_s = lo_s.rsplit(" ", 1)
                lab = lo_s.strip() if c == "B" else ((pre_s[0] + " " if len(pre_s) == 2 else "") + hi_s).strip()
            elif len(parts) != 2:
                lab = lab.strip() + ("（低案）" if c == "B" else "（高案）")
            for k_, lo_, hi_, _ in getattr(self, "relabel", ()):
                if k_ in a:
                    lab = lo_ if c == "B" else hi_
            rel = self.N("圖1", f"營運單項：{lab}（相對基準）", "Sens", f"{c}{j}")
            show = f"營運單項：{lab}"
            if len(show) > 64:            # 太長才截短，並保留尾端（設定值或低案／高案），避免兩側同名
                show = show[:44] + "…" + show[-16:]
            out.append((show, self.calc("圖1", f"營運單項：{lab} 的目標價", self.tp * (1 + rel), f"{self.tp_cell} ×（1 ＋ Sens!{c}{j}）")))
            if len(out) == n:
                break
        return out

    def sec1(self, intro, props, t1_take, extra=None, c1_more="", t1_how="標「假設」的項目在模型裡沒有公司揭露或第三方數字可對。"):
        self.readings(self.auto_extra() if extra is None else extra)
        U, un = self.U, self.unit
        flip_txt = "；".join(f"{nm}是 {fmt(v, self.pd)} {un}（{spct(U(v))}，{rt}）" for nm, v, rt in self.flips)
        c1 = card("c1", "圖 1", "把量換低、把關鍵假設換掉，評等會變嗎？",
                  f"<b>{self.vol_sentence().replace('不會變：', '量換低不會變：', 1) if self.flips else self.vol_sentence()}</b>" + (f"圖上測過的讀法裡會改變評等的：{flip_txt}。" if self.flips else "圖上列出的其他讀法都不改變評等（單項敏感度見圖 3 與第 9 節）。") + c1_more,
                  self.body1, self.how1 + ("「營運單項」取自模型的目標價敏感度表（" + getattr(self, "one_note", "一次只改一項；") + "低案、高案是模型輸入頁的兩個設定（多數是輸入值的低與高，少數是兩種設定，不代表目標價的低與高）；圖上每項取影響較大的一側，同一項的另一側若會改變評等也一併列出；其餘單項見圖 3）。" if any(nm.startswith("營運單項") for nm, _ in self.cases) else ""), self.src1)
        t1 = tcard("t1", "表 1", "模型的命題拆成哪幾項？每一項怎麼設？", t1_take, table(["命題的一項", "基準情境怎麼設", "依據與疑點"], props, num_from=9), t1_how, "PL 情境 B 推導區塊；Recon 對照列；Val。")
        return sec("s1", "1　命題與核心問題", intro) + c1 + t1

    def seg(self, SEG, src="summ", note="", how="", rev="營收", y0=2025, pre=None):
        """分部營收堆疊圖（基準情境，y0–FY2029）。SEG＝[(顯示名, PL 標籤[, 來源 summ／blk／rest])]。"""
        YS = [f"FY{y + self.yo}" for y in range(y0, 2030)]
        cols = "CDEFG"[y0 - 2025:]
        o = 2026 - y0
        getb = lambda lab: self.blk("圖6", "B", lab, cols=cols)
        gets = lambda lab: self.summ("圖6", "B", lab, cols)
        get = gets if src == "summ" else getb
        revB = self.summ("圖6", "B", rev, cols)
        segB = [(t[0], (get(t[1]) if len(t) == 2 else t[1] if t[2] == "vals" else (getb if t[2] == "blk" else gets)(t[1]))) for t in SEG if len(t) == 2 or t[2] != "rest"]
        for t in SEG:
            if len(t) == 3 and t[2] == "rest":
                segB.append((t[0], [self.calc("圖6", f"{t[0]} {YS[i]}（基準）", revB[i] - sum(ys[i] for _, ys in segB), "營收 − 其他各塊") for i in range(len(YS))]))
        self.segB, self.revB = segB, revB
        d = [(nm, self.calc("圖6", f"{nm} 營收變動 2026→2028（基準）", ys[o + 2] - ys[o], "PL 情境 B 該分部 FY2028 − FY2026")) for nm, ys in segB]
        inc = self.calc("圖6", "營收變動 2026→2028（基準）", revB[o + 2] - revB[o], "PL 摘要 營收 FY2028 − FY2026")
        ds = sorted(d, key=lambda t: -abs(t[1]))
        top = ds[0]
        self.seg_top = top
        near = f"，其次{ds[1][0]}（{('增加 ' if ds[1][1] >= 0 else '減少 ') + fmt(abs(ds[1][1]), 0 if revB[o] >= 20 else 1 if revB[o] >= 5 else 2)}）" if len(ds) > 1 and abs(ds[1][1]) > 0.8 * abs(top[1]) else ""
        sh28 = [(nm, self.calc("圖6", f"{nm} 占營收（2028，基準）", ys[o + 2] / revB[o + 2], "該分部 ÷ 營收 FY2028")) for nm, ys in segB]
        big28 = max(sh28, key=lambda t: t[1])
        sg = lambda v: ("增加 " if v >= 0 else "減少 ") + fmt(abs(v), 0)
        rows = [[nm] + [fmt(v, 1) for v in ys] for nm, ys in segB] + [["營收合計"] + [fmt(v, 1) for v in revB]]
        yrs = [y[2:] for y in YS]
        pre0 = pre
        pre = ("2025、2026 年的營收合計是實績，分部拆分含模型假設（公司沒有按這幾塊完整揭露）；" if self.na == 2 else "2025 年的營收合計是實績，分部拆分含模型假設（公司沒有按這幾塊完整揭露）；") if y0 == 2025 else "模型沒有列 2025 年的分部拆分，圖從 2026 年開始；"
        sd_ = 0 if revB[o] >= 20 else 1 if revB[o] >= 5 else 2
        sg = lambda v: ("增加 " if v >= 0 else "減少 ") + fmt(abs(v), sd_)
        sa = getattr(self, "seg_assumed", None)
        return card("c6", "圖 6", "營收由哪幾塊組成？（分部占比是模型假設）" if sa else "營收由哪幾塊組成？變動來自哪一塊？",
                    (f"基準情境營收 2026 年 {fmt(revB[o], sd_)} → 2028 年 {fmt(revB[o + 2], sd_)} {self.munit}（{sg(inc)}）。<b>各塊的金額＝總營收 × 模型假設的占比</b>（2028 年{big28[0]}占 {pct(big28[1], 0)}），所以各塊的增減只是占比假設的結果，不能讀成營收變動來自哪一塊。{sa}{note}" if sa else
                     f"基準情境營收 2026 年 {fmt(revB[o], sd_)} → 2028 年 {fmt(revB[o + 2], sd_)} {self.munit}（{sg(inc)}），這兩年變動最大的一塊是<b>{top[0]}（{sg(top[1])}）</b>{near}。2028 年占營收最大的是{big28[0]}（{pct(big28[1], 0)}）。{note}"),
                    bar_chart(YS, [{"name": nm, "y": ys} for nm, ys in segB], self.munit, stacked=True, **({"split": self.na} if y0 == 2025 else {})) + fold(table([self.munit] + YS, rows), "展開分部營收表"),
                    (pre if pre0 is None else pre0) + self.est_note() + how, "PL 情境 B 的分部營收列與營收列。")

    def scen3(self, cid, kind, title, label, unit, src="blk", cols="DEFG", scale=1.0, d=0, take=None, how="", nth=0, ref=None, ymin=None):
        """三情境折線（同一列）。回傳卡片；序列存 self.s3[cid]＝(A,B,C)。"""
        get = (lambda sc: self.summ(kind, sc, label, cols)) if src == "summ" else (lambda sc: self.blk(kind, sc, label, cols, nth=nth))
        A, B, Cc = (get(sc) for sc in "ABC")
        if not hasattr(self, "s3"):
            self.s3 = {}
        self.s3[cid] = (A, B, Cc)
        y0 = 2025 if cols[0] == "C" else 2026
        X = [("FY" if self.fyfmt else "") + str(y0 + self.yo + i) for i in range(len(cols))]
        i28 = 2028 - y0
        f = lambda v: fmt(v * scale, d)
        last = len(cols) - 1
        ser = [{"name": "樂觀", "y": [v * scale for v in A], "color": C[1], "dash": True, "label_pts": [i28, last]}, {"name": "基準", "y": [v * scale for v in B], "color": C[0], "label_pts": list(range(len(cols)))},
               {"name": "保守", "y": [v * scale for v in Cc], "color": C[2], "dash": True, "label_pts": [i28, last]}]
        tk = take or f"2028 年：樂觀 {f(A[i28])}、<b>基準 {f(B[i28])}</b>、保守 {f(Cc[i28])} {unit}。"
        if not take and not (min(A[i28], Cc[i28]) - 1e-12 <= B[i28] <= max(A[i28], Cc[i28]) + 1e-12):
            tk += "基準不在樂觀與保守之間；原因見下方「怎麼算的」的推論。" if "推論" in (how or "") else "基準不在樂觀與保守之間；原因在各情境的推導路徑，本頁沒有拆解（見模型的情境推導區塊）。"
        elif not take and A[i28] < Cc[i28] - 1e-12:
            tk += "這一項樂觀情境反而較低（原因在情境設定，見模型說明頁）。"
        if B[last] < Cc[last] - 1e-9 and A[last] >= Cc[last] - 1e-9 and (take or "基準不在樂觀與保守之間" not in tk):
            bc = [X[i] for i in range(len(cols)) if B[i] < Cc[i] - 1e-9]
            if self._cons_cut():   # 保守情境的 2029 年顆數係數已不高於基準（2026-12-25 起）：不能再用「保守沒跟著調整」解釋
                tk += ("最後一年" if len(bc) == 1 else "、".join(bc) + " 年") + "基準低於保守，原因在各情境的推導路徑，本頁沒有拆解。"
                return card(cid, kind, title, tk, line_chart(X, ser, unit, ref=ref, ymin=ymin), how or "三個情境的設定見模型說明頁；各情境從圖上數字不同的那一年起分開。", f"PL 三情境{'摘要' if src == 'summ' else '推導區塊'}的「{label}」列。")
            tk += ("最後一年" if len(bc) == 1 else "、".join(bc) + " 年") + "基準低於保守" + ("" if len(bc) == 1 else "（最後一年以外的年份，原因在各情境的推導路徑，本頁沒有拆解）") + "：Siliconomics v0.23 下修後，基準的 ⁠2029 年顆數係數已低於這個模型保守情境原本設定的係數（本頁推論；保守情境的設定還沒跟著調整）。"
            self.base_below_cons = True
        return card(cid, kind, title, tk, line_chart(X, ser, unit, ref=ref, ymin=ymin), how or ("三個情境的設定見模型說明頁；" + (f"{2025 + self.na} 年是錨點年（三情境相同）。" if (2025 + self.na - y0) < len(cols) and abs(A[2025 + self.na - y0] - Cc[2025 + self.na - y0]) < 1e-9 * max(1, abs(A[2025 + self.na - y0])) else "各情境從圖上數字不同的那一年起分開。")), f"PL 三情境{'摘要' if src == 'summ' else '推導區塊'}的「{label}」列。")

    # ── 2 估值 ──
    def sec_val(self, extra_note=""):
        N, S, r, U = self.N, self.S, self.r, self.U
        un = self.unit
        cd = f"（{self.cons_date}）" if self.cons_date else ""
        four = [("現金流折現（DCF）", self.tp_dcf), ("同業比較" + ("" if self.noadj else "（加歷史倍數調整）"), self.tp_cadj), ("兩法各半（主要目標價）", self.tp), (f"{self.cons_nm[:-3]}{cd}", self.tp_cons)]
        both = "都低於" if max(self.tp_dcf, self.tp_cadj) < self.px else "都高於" if min(self.tp_dcf, self.tp_cadj) > self.px else "一高一低，夾著"
        ratio = self.calc("估值", "共識 ÷ 模型目標價", self.tp_cons / self.tp, "市場共識目標價 ÷ 加權目標價")
        c2 = card("c2", "圖 2", "四個目標價對現價，各在哪裡？",
                  f"模型的兩個方法{both}現價 {fmt(self.px, self.pd)} {un}：現金流折現 {fmt(self.tp_dcf, self.pd)}、同業比較 {fmt(self.tp_cadj, self.pd)}，各半得 <b>{fmt(self.tp, self.pd)} {un}（{spct(self.up)}）</b>。{self.cons_nm} {fmt(self.tp_cons, self.pd)} {un}是模型的 {fmt(ratio, 2)} 倍{'；那是 ' + self.cons_date + ' 的資料，當時股價與現在不同，只能粗略對照' if self.cons_date else ''}。",
                  hbar_chart(four, un, colors=[C[0], C[1], RCOL[self.rate], "#9aa0a6"], ref=(self.px, f"現價 {fmt(self.px, self.pd)}"), ml=260),
                  f"目標價都是 12 個月後的價值。目標倍數＝同業中位數 × 歷史倍數調整（本公司十年倍數 ÷ 同業十年倍數）。現金流折現：折現率 {pct(self.wacc, 1)}、永續成長率 {pct(self.g, 1)}。同業比較：同業前瞻{self.mult}中位數 {fmt(self.pe_peer, 2 if self.pb else 1)} 倍 × 歷史倍數調整 {fmt(self.rm, 2)} × 12 個月後的前瞻{self.per} {fmt(self.eps_ntm, self.ed)} {un}；不調整是 {fmt(self.tp_craw, self.pd)} {un}。權重各 {pct(self.w_dcf, 0)} 是假設。共識只作對照。{extra_note}",
                  "Val 目標價彙總各列；In 權重。")
        ev = [N("表2", f"企業價值 {s}", "Val", f"{c}{r('Val', '企業價值 EV', exact=self.has('Val', '企業價值 EV', exact=True))}") for s, c in zip(SC, "BCD")]
        tvs = [N("表2", f"終值占企業價值 {s}", "Val", f"{c}{r('Val', '其中：終值現值占 EV')}") for s, c in zip(SC, "BCD")]
        rel = [self.calc("表2", f"現金流折現相對現價 {s}", U(v), "現金流折現情境價值 ÷ 現價 − 1") for s, v in zip(SC, self.dcfS)]
        relw = self.calc("表2", "現金流折現加權相對現價", U(self.tp_dcf), "現金流折現目標價 ÷ 現價 − 1")
        self.dcf_rel = rel
        dcf_rows = [[f"每股價值（12 個月後，{un}）"] + [fmt(v, 0) for v in self.dcfS] + [fmt(self.tp_dcf, self.pd)], ["相對現價"] + [spct(v, 1) for v in rel] + [spct(relw, 1)],
                    ["情境權重"] + [pct(v, 0) for v in self.wS] + ["100%"], [f"企業價值（{self.munit}）"] + [fmt(v, 0) for v in ev] + ["—"], ["終值占企業價值"] + [pct(v, 0) for v in tvs] + ["—"]]
        t2 = tcard("t2", "表 2", "現金流折現：三個情境各值多少？",
                   f"樂觀 {fmt(self.dcfS[0], 0)} {un}（{spct(rel[0], 1)}）、<b>基準 {fmt(self.dcfS[1], 0)} {un}（{spct(rel[1], 1)}）</b>、保守 {fmt(self.dcfS[2], 0)} {un}（{spct(rel[2], 1)}）；括號是相對現價。" + ("保守情境算出負值，模型照列、沒有截為 0。" if min(self.dcfS) < -1e-9 else "每股價值的下限是 0。" if min(self.dcfS) < 1e-9 else "") + self._bbc_dcf(),
                   table(["項目"] + SC + ["加權"], dcf_rows), f"明確期到 ⁡{self.dcf_last()} 年，之後用永續成長。", f"Val!B{self.dcfS_row}:D{self.dcfS_row} 與企業價值、終值占比列；In 情境權重。")
        t3 = self.val_t3()
        return sec("s2", "2　估值") + c2 + t2 + t3

    def val_t3(self):
        N, S, r, U = self.N, self.S, self.r, self.U
        un = self.unit
        p0, p1 = r("Val", f"同業與前瞻 {self.PX}"), r("Val", f"同業前瞻 {self.PX} 中位數")
        pd_ = 2 if self.pb else 1
        peers = []
        for j in range(p0 + 1, p1):
            if isinstance(self.raw("Val", f"C{j}"), float):
                peers.append((re.sub(r"（.*", "", S("表3", f"同業 {j}", "Val", f"A{j}")), N("表3", f"同業前瞻{self.mult} {j}", "Val", f"C{j}")))
        self.peer_date = S("表3", "同業資料日", "Val", f"D{p0 + 1}")
        own10 = None if self.noadj else N("表3", f"本公司十年前瞻{self.mult}中位數", "Val", f"B{r('Val', '本公司 10 年中位數')}"); peer10 = N("表3", "同業十年中位數的中位數", "Val", f"B{r('Val', '同業 10 年中位數的中位數')}")
        prow = [[nm, fmt(v, pd_)] for nm, v in peers] + [["中位數", fmt(self.pe_peer, pd_)]]
        adj = "打折" if self.rm < 1 else "加成"
        npeer = ""
        if self.has("Val", "納入的同業家數") and isinstance(self.raw("Val", f"B{r('Val', '納入的同業家數')}"), float):
            npv = N("表3", "歷史倍數比值納入的同業家數", "Val", f"B{r('Val', '納入的同業家數')}")
            npeer = f"（十年比值只用有足夠年數的 {fmt(npv, 0)} 家同業）" if npv != len(peers) else ""
        t3 = tcard("t3", "表 3", "同業比較：同業現在幾倍？",
                   (f"{len(peers)} 家同業前瞻{self.mult}中位數 <b>{fmt(self.pe_peer, pd_)} 倍</b>；{self.P}{getattr(self, "noadj_why", "的歷史倍數有效年數不足")}，模型<b>不做歷史倍數調整</b>（係數 1），同業比較法是 {fmt(self.tp_cadj, self.pd)} {un}。" if self.noadj else f"{len(peers)} 家同業前瞻{self.mult}中位數 <b>{fmt(self.pe_peer, pd_)} 倍</b>；{self.P}十年來的倍數是同業的 {self._rmtxt(own10, peer10, pd_)}，所以目標倍數{adj}{npeer}。<b>這個{adj}讓同業比較法由 {fmt(self.tp_craw, self.pd)} 變成 {fmt(self.tp_cadj, self.pd)} {un}</b>。"),
                   table(["公司", f"前瞻{self.mult}（倍）"], prow), (f"同業資料日 {self.peer_date}；倍數＝股價 ÷ 下一個會計年度末的共識每股淨值（個別來源見模型）。" if self.pb else f"同業資料日 {self.peer_date}（倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變）。同業比較用的每股盈餘是 12 個月後起算的一年，同業倍數是現在起算的一年，兩者差一年。"), "Val 同業表、相對倍數調整各列。")
        return t3

    # ── 3 敏感度 ──
    def sec_sens(self, eps_note=""):
        N, r = self.N, self.r
        h0 = r("Sens", "加權目標價相對基準")
        SHORT = {"折現率（WACC）": "折現率低／高一個百分點", "折現率 WACC": "折現率低／高一個百分點", "股權風險係數": "β 低／高", "股權風險溢酬": "股權風險溢酬 4%／6%", "永續成長率": "永續成長率低一個百分點", "永續期新投資報酬率": "永續期新投資報酬率高於折現率",
                 "資本支出": "資本支出占營收 ±1 個百分點", "營運資金": "營運資金占營收 低／高", "淨現金不含": "淨現金不含權益投資", "終值改用": "終值改用另一種算法", "美元口徑": "改用美元利率折現",
                 "加權目標價中 DCF": "現金流折現權重 30%／70%", "DCF 權重調低": "現金流折現權重 30%／70%", "產業 β": "β 低／高", "DCF 權重 0.3": "現金流折現權重 30%／70%", "WACC −1": "折現率低／高一個百分點", "DCF 終值改用": "終值改用另一種算法", "同業比較法不加": "同業比較不加歷史倍數調整", "產業部署 GW": "量：改用資料中心層讀數"}
        tv = []
        for j in range(h0 + 2, h0 + getattr(self, "tor_n", 200)):
            a = self.idx["Sens"].get(j, {}).get("A")
            if not isinstance(a, str) or a.strip().startswith(("最大變動", "快照", "核對")):
                break
            if self.pb:
                nm = next((v for k, v in SHORT.items() if a.strip().startswith(k) and not a.strip().startswith("資本支出（")), re.sub(r"（(?![^）]*情境)[^）]*）", "", a.strip())[:44])
            else:
                nm = next((v for k, v in SHORT.items() if a.strip().startswith(k)), re.sub(r"（[^）]*）", "", a.strip())[:44])
            for k_, _, _, pr_ in getattr(self, "relabel", ()):
                if k_ in a:
                    nm = pr_
            lo, hi = self.raw("Sens", f"B{j}"), self.raw("Sens", f"C{j}")
            lo = N("圖3", f"{nm} 低案", "Sens", f"B{j}") if isinstance(lo, float) else None
            hi = N("圖3", f"{nm} 高案", "Sens", f"C{j}") if isinstance(hi, float) else None
            if lo is not None or hi is not None:
                tv.append((nm, lo, hi))
        tv.sort(key=lambda t: -max(abs(x) for x in t[1:] if x is not None))
        self.tv = tv
        big = lambda t: max((x for x in t[1:] if x is not None), key=abs)
        vol = next((t for t in tv if t[0] == "量：改用資料中心層讀數"), None)
        only_val = all(any(k in t[0] for k in ("折現", "β", "股權", "永續", "資本支出", "營運資金", "淨現金", "終值", "美元", "權重", "同業比較", "量：")) for t in tv)
        scope = f"在估值設定與量這 {len(tv)} 項裡，" if only_val else ""
        vtxt = "" if self.noalt else f"量（改用資料中心層讀數）是 {spct(self.alt_d)}" + (f"，排第 {tv.index(vol) + 1}。" if vol else "（不在這張表內，取自對帳頁）。")
        f3 = lambda t: spct(t[1] if t[2] is None else t[2] if t[1] is None else big(t)) if (t[1] is None or t[2] is None) else f"{spct(t[1])}／{spct(t[2])}"
        c3 = card("c3", "圖 3", "哪幾項最能推動目標價？",
                  f"{scope}影響最大的是<b>{tv[0][0].replace('量：', '')}</b>（{f3(tv[0])}），其次{tv[1][0].replace('量：', '')}（{f3(tv[1])}）、{tv[2][0].replace('量：', '')}（{f3(tv[2])}）。{vtxt}{self.boundary_sentence()}",
                  tornado(tv[:8]),
                  f"除權重類（同時改多個權重）外，一次只改一項、其餘不動。圖上是影響最大的 8 項（共 {len(tv)} 項）；括號內兩個數字依序是低案／高案。只有一個方向的項目只畫一條，顏色不代表低或高。「低案／高案」指輸入值或項目名稱中前後兩個設定，不代表目標價的低與高（例如折現率越低目標價越高）。" + ("這張表只有估值設定與量；營運假設（售價、份額、產能等）的目標價影響在模型敏感度表上方，見圖 1 的「營運單項」。" if (only_val and any(nm.startswith("營運單項") for nm, _ in self.cases)) else ("這張表只有估值設定與量；模型沒有營運假設對目標價的敏感度，營運假設對每股盈餘的影響見圖 4。" if only_val else "")),
                  f"Sens!B{h0 + 2}:C{h0 + 1 + len(tv)}。")
        # 營運假設：FY2028 EPS 相對基準（情境 A 為底）
        hdr = next((i for i in sorted(self.idx["Sens"]) if i < 10 and str(self.idx["Sens"][i].get("A", "")).strip() in ("案例", "驅動")), None)
        col = None if hdr is None else next((c for c, v in self.idx["Sens"][hdr].items() if isinstance(v, str) and v.strip().startswith("FY2028 EPS") and "相對基準" in v), None)
        if col is None and hdr is not None:      # 「FY2028 EPS」與「相對基準」分成兩欄的版面
            cs = sorted(self.idx["Sens"][hdr], key=lambda c_: (len(c_), c_))
            for a_, b_ in zip(cs, cs[1:]):
                if str(self.idx["Sens"][hdr][a_]).strip().startswith("FY2028 EPS") and str(self.idx["Sens"][hdr][b_]).strip() == "相對基準":
                    col = b_
        if col is None:
            self.te = []
            return sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + re.sub(r"營運假設對每股盈餘的影響見圖 4。?", "模型沒有另列營運假設對每股盈餘的敏感度表。", c3)
        hv = self.idx["Sens"][hdr][col]
        a1 = str(self.raw("Sens", "A1"))[:60]
        base_nm = "基準情境" if ("（B）" in hv or "情境 B" in a1 or any("EPS" in str(v) and "情境 B" in str(v) for v in self.idx["Sens"][hdr].values())) else "樂觀情境"
        self.eps_base = base_nm
        dircol = next((c for c, v in self.idx["Sens"][hdr].items() if isinstance(v, str) and v.strip() == "方向"), None)
        items = []
        j = hdr + 2
        while True:
            a = self.idx["Sens"].get(j, {}).get("A")
            if not isinstance(a, str) or a.startswith("讀法") or not isinstance(self.raw("Sens", f"{col}{j}"), float):
                break
            a = a.strip()
            if dircol:
                a = re.sub(r"（[^）]*）", "", re.sub(r"[：:](低|高)$", "", a)).strip().replace(" ", "") + " " + str(self.idx["Sens"][j].get(dircol, ""))
            if not (a.startswith("情境") or "讀法" in a or a.startswith("顆數情境") or any(s_ in a for s_ in getattr(self, "te_skip", ()))):
                items.append((a, j))
            j += 1
        norm_ = lambda x: re.sub(r"[\d.,+＋−\-×x%低高]", "", x)
        def pname(a, b):
            k = 0
            while k < min(len(a), len(b)) and a[k] == b[k]:
                k += 1
            k = k if a[:k].endswith(("：", "（", ":")) else (a.rfind(" ", 0, k) + 1 if " " in a[:k] else 0)
            return f"{a}／{b[k:] if k else b}"
        te, k = [], 0
        while k < len(items):
            a, ja = items[k]
            if k + 1 < len(items) and a != items[k + 1][0] and (norm_(a) == norm_(items[k + 1][0]) or (a.endswith("（低）") and items[k + 1][0].endswith("（高）") and a[:2] == items[k + 1][0][:2])):
                b, jb = items[k + 1]
                nm = pname(a, b)
                for k_, _, _, pr_ in getattr(self, "relabel", ()):
                    if k_.replace(" ", "") in nm.replace(" ", ""):
                        nm = pr_
                te.append((nm, N("圖4", f"{nm} 前者 ⁡2028 年每股盈餘相對基準", "Sens", f"{col}{ja}"), N("圖4", f"{nm} 後者 ⁡2028 年每股盈餘相對基準", "Sens", f"{col}{jb}")))
                k += 2
            else:
                te.append((a, N("圖4", f"{a} ⁡2028 年每股盈餘相對基準", "Sens", f"{col}{ja}"), None))
                k += 1
        te.sort(key=lambda t: -max(abs(x) for x in t[1:] if x is not None))
        self.te = te
        f2 = lambda t: spct(t[1]) if t[2] is None else f"前者 {spct(t[1])}、後者 {spct(t[2])}"
        te = [t for t in te if any(x is not None and abs(x) > 1e-9 for x in t[1:])]
        self.te = te
        c4 = card("c4", "圖 4", "營運假設裡，哪幾項最能推動 ⁡2028 年每股盈餘？",
                  f"相對{base_nm}的 ⁡2028 年每股盈餘，影響最大的是<b>{te[0][0]}</b>（{f2(te[0])}），其次 {te[1][0]}（{f2(te[1])}）與 {te[2][0]}（{f2(te[2])}）。{eps_note}",
                  tornado(te[:8], lo_name="前者", hi_name="後者").replace("加權目標價相對基準的變動", f"⁡2028 年每股盈餘相對{base_nm}的變動"),
                  f"這張圖的比較基準是{base_nm}，單位是 ⁡2028 年每股盈餘，不是目標價。每一條的名稱寫「前者／後者」兩個設定，藍色是前者、橘色是後者；只有一個設定的只畫一條。不含模型標為「讀法」（校準口徑）與整組情境的列，也不含對每股盈餘沒有影響的估值參數。",
                  f"Sens!{col}{hdr + 2}:{col}{j - 1}。")
        return sec("s3", "3　敏感度", "圖 3 是加權目標價相對基準的變動；圖 4 是 ⁡2028 年每股盈餘的變動。") + c3 + c4

    # ── 4 反向 DCF ──
    def sec_rev(self):
        N, r, S = self.N, self.r, self.S
        if self.has("RevDCF", "現價隱含的 WACC"):
            iw = N("表4", "現價隱含的折現率", "RevDCF", f"B{r('RevDCF', '現價隱含的 WACC')}")
        else:
            last = max(j for j, d in self.idx["RevDCF"].items() if 48 < j < 90 and isinstance(d.get("D"), float))
            iw = N("表4", "現價隱含的折現率", "RevDCF", f"D{last}")
        im = N("表4", "現價隱含的營業利益率", "RevDCF", f"B{r('RevDCF', '現價隱含的營業利益率' if self.has('RevDCF', '現價隱含的營業利益率') else '現價隱含的 EBIT 率')}"); mm = N("表4", "模型的等效營業利益率", "RevDCF", f"B{r('RevDCF', '模型：基準的等效營業利益率' if self.has('RevDCF', '模型：基準的等效營業利益率') else '模型：基準的等效 EBIT 率')}")
        ir = N("表4", "現價隱含的營收倍數", "RevDCF", f"B{r('RevDCF', '現價隱含的營收倍數' if self.has('RevDCF', '現價隱含的營收倍數') else '現價隱含的放大倍數')}"); iev = N("表4", "企業價值需為模型的倍數", "RevDCF", f"B{r('RevDCF', 'EV 需放大為模型的倍數' if self.has('RevDCF', 'EV 需放大為模型的倍數') else 'EV 須調整為模型的倍數')}")
        self.iw, self.ir, self.im, self.mm, self.iev = iw, ir, im, mm, iev
        bound = False
        if self.has("RevDCF", "核對：隱含 WACC 下的每股價值"):
            resid = N("表4", "隱含折現率下的每股價值 − 支持現價所需值", "RevDCF", f"B{r('RevDCF', '核對：隱含 WACC 下的每股價值')}")
            bound = abs(resid) > max(5, 0.005 * self.px)
        bound = bound or any(isinstance(v, str) and "仍不足" in v for d_ in self.idx["RevDCF"].values() for c_, v in d_.items() if c_ != "A")
        self.rev_bound = bound
        arow = next((str(dd.get("A")) for jj, dd in sorted(self.idx["RevDCF"].items()) if str(dd.get("A", "")).strip().startswith("(a)")), "")
        mm_ = re.search(r"(20\d\d)E?–(?:FY)?(20\d\d)", arow)
        span = f"{mm_.group(1)}–{mm_.group(2)}" if mm_ else "2027–2032"
        self.rev_span = span
        d = "降到" if iw < self.wacc else "升到"
        bw = "壓到搜尋下界" if iw < self.wacc else "拉高到搜尋上界"
        d2 = "升到" if im > mm else "降到"
        sc0 = getattr(self, "rev_scope", "")
        rv = [["折現率", pct(self.wacc, 1), (f"{bw} {pct(iw, 1)} 仍不夠" if bound else pct(iw, 1))], [f"⁡{span} 年{sc0}等效營業利益率（按現值貢獻加權）", pct(mm, 1), pct(im, 1) + ("（超過 100%，做不到）" if im > 1 else "")], [f"⁡{span} 年{sc0}營收", "1 倍", f"{fmt(ir, 2)} 倍"]]
        lead = "現價比基準情境的現金流折現高" if iev > 1 else "現價比基準情境的現金流折現低"
        sc_ = getattr(self, "rev_scope", "")
        rev_s = f"⁡{span} 年每年{sc_}營收是模型的 <b>{fmt(ir, 2)} 倍</b>" + ("" if self.has("RevDCF", "現價隱含的營收倍數") else "（模型的做法是把這幾年的自由現金流與終值等比例放大，近似於營收倍數）")
        mar_s = f"{sc_}等效營業利益率由 {pct(mm, 1)} {d2} {pct(im, 1)}"
        mar_x = f"等效營業利益率要由 {pct(mm, 1)} 升到 {pct(im, 1)}，超過 100%，單靠它做不到"
        wac_x = f"<b>折現率即使由 {pct(self.wacc, 1)} {bw} {pct(iw, 1)} 也不夠</b>"
        wac_s = f"折現率由 {pct(self.wacc, 1)} {d} <b>{pct(iw, 1)}</b>"
        if bound and im > 1:
            rv_txt = f"{wac_x}；{mar_x}；模型測的三項裡只剩營收一項：{rev_s}。"
        elif bound:
            rv_txt = f"{wac_x}；只剩兩條路：{mar_s}，或 {rev_s}。"
        elif im > 1:
            rv_txt = f"兩條路：{wac_s}，或 {rev_s}；{mar_x}。"
        else:
            rv_txt = f"三選一：{wac_s}，或{mar_s}，或 {rev_s}。"
        t4 = card("t4", "表 4", "股價要成立，哪一項要變成多少？",
                  f"{lead}。以基準情境倒推，" + rv_txt + f"也就是{sc_}企業價值要是模型的 {fmt(iev, 2)} 倍。" + getattr(self, "rev_scope_note", ""),
                  table(["要改的那一項", "模型", "現價隱含"], rv),
                  f"每次只改一項，求基準情境的現金流折現每股價值等於現價（折回評價日）；營業利益率與營收只調整 ⁡{span} 年，之前的年度不動。" "這是只看現金流折現那一半、而且只看基準情境。" + (f"這裡的營業利益口徑是模型反向 DCF 頁的「{re.sub(chr(65307) + '.*', '）', str(self.raw('RevDCF', 'A' + str(r('RevDCF', '營業利益 EBIT')))))}」。" if not self.has("RevDCF", "現價隱含的營業利益率") else ""), "RevDCF 各反解列；Val 折現率。")
        return sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

    # ── 5 損益 ──
    def sec_pl(self, eps_take, gaap="IFRS", basis=None):
        N, r = self.N, self.r
        t0 = getattr(self, "pl_t0", None) or (r("PL", "標準損益表") if self.has("PL", "標準損益表") else 0)
        hdr = r("PL", "項目", exact=True, after=t0)
        ISC = list("CDEFGHIJ")
        hy = [str(self.idx["PL"][hdr].get(c, "")).strip() for c in ISC]
        iy = [int(re.search(r"FY(20\d\d)", h).group(1)) for h in hy]
        nA = sum(1 for h in hy if re.match(r"FY20\d\dA", h)) or sum(1 for y in iy if y < self.sy0 + self.na)
        ISY = [f"FY{y}" for y in iy]
        LAB = [("營收", "營收", 1, True), ("營業成本", "營業成本", 1, False), ("毛利", "毛利", 1, True), ("　毛利率", "毛利率", "p", True), ("營業費用", "營業費用", 1, False), ("營業利益", "營業利益", 1, True), ("　營業利益率", "營業利益率", "p", True),
               ("業外", "其他收入", 2, False), ("稅前利益", "稅前利益", 1, True), ("所得稅", "所得稅", 1, True), ("少數股權損益", "少數股權損益", 1, False), ("非控制權益", "非控制權益", 1, False), ("特別股股利", "特別股股利", 2, False), ("歸屬母公司淨利", "稅後淨利", 1, False), ("股數（十億股）", "股數", 3, True), (f"每股盈餘（{self.unit}）", "EPS", 2, False)]
        isv, rows_ = {}, []
        for nm, lab, d, ex in LAB:
            if lab in ("少數股權損益", "非控制權益", "特別股股利") and not self.has("PL", lab, after=hdr, before=hdr + 22):
                continue
            alts = {"稅後淨利": ["歸屬母公司淨利", "稅後淨利（歸屬母公司）", "稅後淨利"], "股數": ["加權股數", "基本股數", "稀釋股數", "股數"], "毛利": ["毛利"], "營收": ["營收"]}.get(lab, [lab])
            exf = lambda a: (ex and a == lab and lab in ("毛利", "營收", "毛利率", "營業利益", "營業利益率", "稅前利益", "所得稅") and self.has("PL", a, exact=True, after=hdr, before=hdr + 22))
            lab_ = next((a for a in alts if self.has("PL", a, exact=exf(a), after=hdr, before=hdr + 22)), None)
            if lab_ is None and lab == "股數":
                continue
            j = r("PL", lab_, exact=exf(lab_), after=hdr, before=hdr + 22)
            if lab == "股數" and self.raw("PL", f"B{j}") == "百萬股":
                nm, d = "股數（百萬股）", 0
            if lab == "股數" and self.raw("PL", f"B{j}") == "十億股":
                nm, d = "股數（十億股）", 2
            if lab == "所得稅" and "非控制權益" in str(self.raw("PL", f"A{j}")):
                nm = "所得稅與非控制權益"
            if lab == "稅後淨利" and lab_ == "稅後淨利" and not self.has("PL", "稅後淨利（歸屬母公司）", after=hdr, before=hdr + 22):
                nm = "稅後淨利"
            isv[nm.strip()] = self.row_opt("表5", nm.strip(), "PL", j, ISC, ISY)
            rows_.append([nm] + [("—" if v is None else pct(v, 1) if d == "p" else fmt(v, (self.ed if lab == "EPS" else d))) for v in isv[nm.strip()]])
        self.isv = isv
        epsA, epsB, epsC = self.eps3()
        self.epsA, self.epsB, self.epsC = epsA, epsB, epsC
        he = [v for y, v in zip(iy, isv[f"每股盈餘（{self.unit}）"]) if y < self.sy0]
        nh = len(he)
        X = [f"FY{y}" for y in iy if y < self.sy0] + [f"FY{self.sy0 + i}" for i in range(5)]
        if basis is None:
            basis = ("韓國採用的國際財務報導準則（K-IFRS）合併財報。2026 年含已公布各季實績與第四季估計。" if self.unit == "韓元" else "台灣採用的國際財務報導準則（IFRS）合併財報，歸屬母公司。2026 年含已公布各季實績與第四季估計。")
        c5 = card("c5", "圖 5", "每股盈餘往哪裡走？", eps_take,
                  line_chart(X, [{"name": "樂觀", "y": [None] * (nh + 1) + epsA[1:], "color": C[1], "dash": True, "label_pts": [nh + 3, nh + 4]},
                                 {"name": "基準", "y": he + epsB, "color": C[0], "label_pts": [nh, nh + 1, nh + 2, nh + 3, nh + 4]},
                                 {"name": "保守", "y": [None] * (nh + 1) + epsC[1:], "color": C[2], "dash": True, "label_pts": [nh + 4]}], f"{self.unit}／股", split=nh + self.na),
                  basis, getattr(self, "pl_src", "PL 上方三情境摘要的 EPS 列；標準損益表 EPS 列。"))
        rev, opm = isv["營收"], isv["營業利益率"]
        b = nA - 1
        rd_ = 0 if rev[b] >= 20 else 1 if rev[b] >= 5 else 2
        yl = lambda k: f"\u2061{iy[k]} 年"
        conv = [y for y in iy if y > self.sy0 + 4]
        t5 = tcard("t6", "表 5", f"標準損益表（{gaap}；\u2061{iy[0]}{f'–{iy[b]}' if b else ''} 年實績，\u2061{iy[b + 1]}–{iy[-1]} 年基準情境預估）",
                   f"營收 {yl(b)} {fmt(rev[b], rd_)} → {yl(b + 1)} {fmt(rev[b + 1], rd_)} → {yl(b + 2)} {fmt(rev[b + 2], rd_)} → {yl(b + 3)} {fmt(rev[b + 3], rd_)} {self.munit}；營業利益率 {yl(b)} {pct(opm[b], 1)}、{yl(b + 2)} {pct(opm[b + 2], 1)}、{yl(b + 4)} {pct(opm[b + 4], 1)}。",
                   table([self.munit] + [y + ("" if i < nA else " 預估") for i, y in enumerate(ISY)], rows_),
                   (f"\u2061{conv[0]}" + (f"–{conv[-1]}" if len(conv) > 1 else "") + getattr(self, "conv_note", " 年是收斂法延伸，不是由量推導。") if conv else "") + "模型把 \u20602027 年以後標為「對帳中」（上游兩層的量還沒對齊）。", f"PL!C{hdr + 1}:J{hdr + 18}。")
        return sec("s5", "5　損益") + c5 + t5

    # ── 量的各種讀法（圖） ──
    def gw_card(self, cid="c7", kind="圖 7"):
        N, r = self.N, self.r
        Y = ["2026", "2027", "2028", "2029"]
        gwA, gwB, gwC = (self.blk("量", s, "部署 GW") for s in "ABC")
        j = r("Coord", "部署 GW 對 Wattonomics 側讀數：層級值")
        gwW = self.row("量", "部署量 資料中心層換算", "Coord", j, "BCDE", Y)
        gap28 = N("量", "基準 ÷ 資料中心層換算 − 1（2028）", "Coord", f"D{r('Coord', '部署 GW 對 Wattonomics 側讀數：差距')}")
        self.gwA, self.gwB, self.gwC, self.gwW, self.gap28 = gwA, gwB, gwC, gwW, gap28
        ser = [{"name": "樂觀", "y": gwA, "color": C[1], "dash": True, "label_pts": [2, 3]}, {"name": "基準", "y": gwB, "color": C[0], "label_pts": [2, 3]}]
        if max(abs(a - b) for a, b in zip(gwB, gwC)) > 1e-9:
            ser.append({"name": "保守", "y": gwC, "color": C[2], "dash": True, "label_pts": [3]})
        ser.append({"name": "資料中心層換算", "y": gwW, "color": "#ec4647", "label_pts": [2, 3]})
        return card(cid, kind, "「量」有幾種讀法，差多少？",
                    f"⁠2028 年的產業部署量：樂觀 {fmt(gwA[2], 0)} GW、基準 {fmt(gwB[2], 0)}、保守 {fmt(gwC[2], 0)}、資料中心層換算 {fmt(gwW[2], 0)} GW。<b>基準比資料中心層的讀數高 {pct(gap28, 0)}</b>。",
                    line_chart(Y, ser, "GW／年（IT 電力）"),
                    "部署量＝AI 的 IT 資本支出 × 情境顆數係數 ÷ 每 GW 的 IT 資本支出，讀自 Siliconomics。資料中心層換算＝Siliconomics 提供的 Wattonomics 換算值。Wattonomics v0.4.0 的新 GW 已出來，Siliconomics v0.23 已跟著下修 ⁠2028 年與 ⁠2029 年的基準（2026-12-16），本頁讀的是重建後的模型；兩層之間仍有差距，所以另一側讀數照舊並列。",
                    "PL 三情境推導區塊的部署 GW 列；Coord 資料中心層換算列。")

    # ── 8 對帳 ──
    def sec_recon(self, extra_rows=(), extra_cards=""):
        N, r = self.N, self.r
        if hasattr(self, "gwB"):
            rows_ = [["產業部署量 對 資料中心層換算（⁠2028 年）", f"{fmt(self.gwB[2], 1)} GW", f"{fmt(self.gwW[2], 1)} GW", f"模型高 {pct(self.gap28, 0)}；兩層之間的差距還在對帳。換成較低讀數後目標價 {fmt(self.tp_alt, self.pd)} {self.unit}，{self.rate_alt}"]]
            lead = f"量直接讀 Siliconomics，但<b>上游兩層之間差 {pct(self.gap28, 0)}</b>（還在對帳）。"
        else:
            rows_ = [["產業部署量：資料中心層換算 ÷ 模型基準（⁠2028 年）", "1", fmt(self.alt_ratio, 2), f"兩層之間的差距還在對帳。換成較低讀數後目標價 {fmt(self.tp_alt, self.pd)} {self.unit}，{self.rate_alt}"]]
            lead = f"量讀自 Siliconomics；<b>資料中心層換算的量是它的 {fmt(self.alt_ratio, 2)} 倍</b>（還在對帳）。"
        if self.noalt:
            rows_, lead = [], f"{self.why_noalt}。"
        e27 = []
        for j in sorted(self.idx["Recon"]):
            a = self.idx["Recon"][j].get("A")
            if isinstance(a, str) and re.match(r"FY20\d\d EPS vs", a) and isinstance(self.raw("Recon", f"B{j}"), float) and isinstance(self.raw("Recon", f"E{j}"), float) and isinstance(self.raw("Recon", f"F{j}"), float):
                ry = a[2:6]; nm = a[14:].strip()
                v = N("表6", f"⁡{ry} 年每股盈餘對照 {nm}", "Recon", f"B{j}"); mv = N("表6", f"⁡{ry} 年每股盈餘 模型基準 {nm}", "Recon", f"E{j}"); d = N("表6", f"⁡{ry} 年每股盈餘差距（基準）{nm}", "Recon", f"F{j}")
                e27.append((nm + (f"（⁡{ry} 年）" if ry != "2027" else ""), v, d))
                rows_.append([f"⁡{ry} 年每股盈餘（基準）對 {nm}", f"{fmt(mv, self.ed if self.unit == "美元" else 1)} {self.unit}", f"{fmt(v, self.ed if self.unit == "美元" else 1)} {self.unit}", f"模型{'高' if d > 0 else '低'} {pct(abs(d), 0)}"])
        e_other = [x for x in e27 if "年）" in x[0]]
        e27 = [x for x in e27 if "年）" not in x[0]]
        self.e27 = e27
        oth_txt = ("另外：" + "、".join(f"{x[0].split('（')[-1][:-1]}每股盈餘比{x[0].split('（')[0]}{'高' if x[2] > 0 else '低'} {pct(abs(x[2]), 0)}" for x in e_other) + "。") if e_other else ""
        rows_ += list(extra_rows)
        rows_.append([f"加權目標價 對 {self.cons_nm}", f"{fmt(self.tp, self.pd)} {self.unit}", f"{fmt(self.tp_cons, self.pd)} {self.unit}", f"共識資料{'是 ' + self.cons_date + ' 的' if self.cons_date else '日期見模型'}，時點與現價日不同，只能粗略對照"])
        rng = f"{spct(min(d for _, _, d in e27), 0)}～{spct(max(d for _, _, d in e27), 0)}" if e27 else ""
        t7 = tcard("t8", "表 6", "模型和各層、和外部預估對得起來嗎？",
                   lead + ((f"和外部預估比：⁡2027 年每股盈餘模型基準相對 {len(e27)} 個來源是 {rng}（負＝模型較低）。" if len(e27) > 1 else f"和外部預估比：⁡2027 年每股盈餘模型基準比{e27[0][0]}{'高' if e27[0][2] > 0 else '低'} {pct(abs(e27[0][2]), 0)}（一個對照來源）。") if e27 else "") + oth_txt + f"{self.cons_nm} {fmt(self.tp_cons, self.pd)} {self.unit}是模型的 {fmt(self.tp_cons / self.tp, 2)} 倍（不同日期，粗略對照）。",
                   table(["對照項目", "本模型", "對照值", "說明"], rows_, num_from=9), "外部預估多為單一來源、日期與現價日不同，只作對照。", "Coord 部署 GW 對照列；Recon 對照列；Val 共識目標價。")
        return sec("s8", "8　對帳") + extra_cards + t7

    # ── 9 資料狀態 ──
    def sec_data(self, inval_items, pend_items, limits, upstream="Siliconomics"):
        # 核對列：掃全活頁簿 A 欄以「核對」「檢查」開頭且有數值的列
        n, bad, near_max = 0, [], 0.0
        for sh, d in self.idx.items():
            for j, cells in d.items():
                a = cells.get("A")
                if isinstance(a, str) and a.strip().startswith(("核對", "檢查")) and any(k in a for k in ("應為 0", "約為 0", "應接近 0", "應約 0")):
                    for c, v in cells.items():
                        if c != "A" and isinstance(v, float):
                            n += 1
                            near_max = max(near_max, abs(v) if abs(v) <= 5 else 0.0)
                            if abs(v) > (5 if ("應接近 0" in a or "應約 0" in a or "約為 0" in a) else 0.01):
                                bad.append(f"{sh}!{c}{j}")
        n_chk = self.calc("表7", "核對格數", float(n), "各頁 A 欄以「核對／檢查」開頭、且標明應為 0（或約為 0、接近 0）的列的數值格數")
        n_bad = self.calc("表7", "不為 0 的核對格數", float(len(bad)), "同上，絕對值超過容許（一般 0.01；標「接近 0」者 5）的格數")
        dates = [["股價", self.px_date], [f"同業前瞻{self.mult}", f"{self.peer_date}（用較早的前瞻{self.per}按股價變動換算）"], [self.cons_nm, self.cons_date or "見模型說明"], ["上游", upstream]]
        okt = ("全數通過（為 0，或只有 0.01 以內的進位差）" if near_max <= 0.01 else f"全數在容許內（標「應為 0」的為 0；標「應接近 0」的最大 {fmt(near_max, 2)}，容許 5）") if not bad else f"有 {len(bad)} 格未通過" + ("：是反向 DCF 的折現率落在搜尋邊界（見表 4），不是計算錯誤" if len(bad) == 1 and getattr(self, "rev_bound", False) and bad[0].startswith("RevDCF") else f"（{'、'.join(bad[:5])}）" + ("；反向 DCF 那一格是折現率落在搜尋邊界（見表 4），不是計算錯誤" if getattr(self, "rev_bound", False) and any(b.startswith("RevDCF") for b in bad) else ""))
        t8 = tcard("t9", "表 7", "模型自己的核對列都通過嗎？這份資料多新？",
                   f"模型版本 {self.ver}，另一側讀數快照狀態 <b>{self.status}</b>；{fmt(n_chk, 0)} 格核對值{okt}。股價是 {self.px_date} 的；市場共識的日期見下表。",
                   table(["資料項", "資料日期或版本"], dates, num_from=9), "核對格＝模型各頁以「核對／檢查」開頭並標明應為 0 的列。", "各頁核對列；Coord 快照狀態；In 現價；Val 同業與共識。")
        return sec("s9", "9　資料狀態") + t8 + box(f"什麼情況會推翻「{self.rate}」（可觀察）", inval_items) + \
            box("新證據可能要改模型輸入的地方（先列出，尚未決定；本頁沒有改模型）", pend_items, cls="pend") + box("模型的已知限制", limits)

    def _rmtxt(self, own10, peer10, pd_):
        raw = self.calc("表3", "本公司十年倍數 ÷ 同業十年倍數（未設上下限）", own10 / peer10, "Val 相對倍數調整：本公司十年倍數 ÷ 同業十年倍數")
        if abs(raw - self.rm) < 0.005:
            return f"{fmt(self.rm, 2)} 倍（{fmt(own10, pd_)} 對 {fmt(peer10, pd_)}）"
        return f"{fmt(raw, 2)} 倍（{fmt(own10, pd_)} 對 {fmt(peer10, pd_)}），模型對這個係數設了上下限、只取 {fmt(self.rm, 2)} 倍"

    def _cons_cut(self):
        """保守情境 2029 年顆數係數是否已降到基準以下（讀 In 頁；沒有這兩列就回 False）。"""
        try:
            b, c = (self.wb.raw("In", f"E{self.r('In', f'um29_{x}', exact=True)}") for x in "BC")
            return c <= b
        except Exception:
            return False

    def _bbc_dcf(self):
        if self.noalt or not (self.dcfS[1] < self.dcfS[2] - 1e-9):
            return ""
        self.base_below_cons = True; self.bbc_dcf = True
        return f"<b>保守情境的每股價值（{fmt(self.dcfS[2], 0)}）高於基準（{fmt(self.dcfS[1], 0)}）</b>：Siliconomics v0.23 下修後，基準從 \u20602029 年起的顆數係數低於這個模型保守情境原本的設定，所以保守情境目前不是下檔情境，卻仍以它的權重進加權目標價（本頁推論）。"

    def std_pend(self):
        inv = (["<b>保守情境沒有跟著下修。</b>這次下修後，基準情境從 \u20602029 年起的顆數係數低於保守情境原本的設定，所以 \u20602029 年以後有些數字基準低於保守" + ("，現金流折現的每股價值也是保守高於基準（表 2）" if getattr(self, "bbc_dcf", False) else "") + "；保守情境目前不是每一項都較低的下檔情境（見圖 5 與各圖說明）。預設：請模型端把保守情境的顆數係數一併調整；本頁沒有改模型。"] if getattr(self, "base_below_cons", False) else [])
        return inv + ([] if self.noalt else [f"<b>基準要不要改用資料中心層讀數。</b>以現有讀數計，加權目標價 {fmt(self.tp, self.pd)} → {fmt(self.tp_alt, self.pd)} {self.unit}，評等{'不變' if self.rate_alt == self.rate else '由' + self.rate + '變成' + self.rate_alt}。Wattonomics v0.4.0 的新 GW 已出來，Siliconomics v0.23 已跟著下修 ⁠2028 年與 ⁠2029 年的基準（2026-12-16），本頁讀的是重建後的模型；兩層之間仍有差距，所以另一側讀數照舊並列。"]) + [
*([] if self.pb else [f"<b>同業比較法的每股盈餘期間。</b>各檔個股共通的口徑疑點：用 12 個月後起算的一年每股盈餘（{fmt(self.eps_ntm, 1)} {self.unit}），同業倍數用現在起算的一年。預設：一併交方法與規格線檢查。"]),
                "<b>對照資料偏舊。</b>共識目標價與外部預估不是現價日的資料；同業倍數是用較早的前瞻" + self.per + "按股價變動換算。預設：下次全面更新時重抓。"]

    def std_inval(self):
        it = []
        tv = getattr(self, "tv", [])
        def tor(test):
            WK = ("情境權重", "DCF 在加權", "現金流折現權重", "DCF 權重")
            al = [(n, f"{n}（{'低案' if k == 1 else '高案'} {spct(x[k])}）") for x in tv for n in [x[0]] for k in (1, 2) if x[k] is not None and test(self.tp * (1 + x[k])) and not n.startswith("量：")]
            nm = [t for n, t in al if not n.startswith(WK)]; wt = [t for n, t in al if n.startswith(WK)]
            wtx = ("權重類的" + "、".join(wt[:2]) + "也會過線。") if wt else ""
            if nm:
                return "圖 3 的單項敏感度裡會過線的有：" + "、".join(nm[:4]) + ("等" if len(nm) > 4 else "") + "。" + wtx
            return ("圖 3 的單項裡只有" + wtx.replace("也會過線", "會過線")) if wt else "圖 3 的單項敏感度（含權重列）沒有一項單獨過線。"
        if self.up_b:
            cross = [nm for nm, v, rt in self.flips if v >= self.up_b[1]]
            it.append(f"<b>往上（{self.up_b[0]}）</b>：加權目標價要到 {fmt(self.up_b[1], self.pd)} {self.unit}，比現在多 {pct(self.up_b[1] / self.tp - 1, 1)}。" + (f"圖 1 列出的讀法裡，{'、'.join(cross)}會過線。" if cross else "圖 1 列出的讀法都到不了。") + tor(lambda v: v >= self.up_b[1]))
        if self.dn_b:
            cross = [nm for nm, v, rt in self.flips if v < self.dn_b[1]]
            it.append(f"<b>往下（{self.dn_b[0]}）</b>：加權目標價跌到 {fmt(self.dn_b[1], self.pd)} {self.unit} 以下，比現在少 {pct(1 - self.dn_b[1] / self.tp, 1)}。" + (f"圖 1 列出的讀法裡，{'、'.join(cross)}會過線。" if cross else "圖 1 列出的讀法都不會跌破。") + tor(lambda v: v <= self.dn_b[1]))
        return it

    def fcf_card(self, cid, kind):
        """無槓桿自由現金流（DCF 頁，基準情境）FY2026–FY2030。"""
        hdr = self.r("DCF", "項目", exact=True)
        cols = {str(v).strip()[:6]: c for c, v in self.idx["DCF"][hdr].items() if isinstance(v, str) and v.strip().startswith("FY20")}
        ys = [f"FY{y}" for y in range(2026, 2031) if f"FY{y}" in cols]
        top = next(self.r("DCF", k) for k in ("情境 B",) if self.has("DCF", k))
        j = self.r("DCF", "無槓桿自由現金流 FCFF", after=top, before=top + 20)
        v = [self.N(kind, f"無槓桿自由現金流（基準）{y}", "DCF", f"{cols[y]}{j}") for y in ys]
        tot = self.calc(kind, f"無槓桿自由現金流 {ys[0]}–{ys[-1]} 合計（基準）", sum(v), f"DCF!{cols[ys[0]]}{j}:{cols[ys[-1]]}{j} 加總")
        self.fcf, self.fcf_tot = v, tot
        neg = [y for y, x in zip(ys, v) if x < 0]
        return card(cid, kind, getattr(self, "fcf_q", "賺到的錢夠不夠付擴產？（無槓桿自由現金流）"),
                    f"基準情境 {ys[0][2:]}–{ys[-1][2:]} 年無槓桿自由現金流合計 <b>{fmt(tot, 1)} {self.munit}（{'正' if tot >= 0 else '負'}）</b>；" + (f"其中 {'、'.join(y[2:] for y in neg)} 年為負。" if neg else "每一年都是正的。"),
                    bar_chart([y[2:] for y in ys], [{"name": "無槓桿自由現金流", "y": v}], self.munit),
                    "無槓桿自由現金流＝稅後營業利益＋折舊攤銷 − 資本支出 − 營運資金增加（不含利息與籌資）。這是現金流折現用的口徑，不等於地圖「收支關卡」的口徑；模型本身沒有另列收支關卡。" + getattr(self, "fcf_note", ""), f"DCF!{cols[ys[0]]}{j}:{cols[ys[-1]]}{j}。")

    def pos(self):
        """現價落在三個情境現金流價值的哪裡（回傳一句話與括號內的距離）。"""
        A_, B_, C_ = self.dcfS; px = self.px
        d = lambda v, lab: (f"約等於{lab}情境" if abs(px / v - 1) < 0.005 else f"比{lab}情境" + ("低 " + pct(1 - px / v, 0) if px < v else "高 " + pct(px / v - 1, 0))) if v > 0 else f"{lab}情境的現金流價值是 0"
        if px < C_: return "比保守情境的現金流價值還低", d(C_, "保守")
        if px < B_: return "落在保守與基準情境的現金流價值之間", d(C_, "保守") + "、" + d(B_, "基準")
        if px < A_: return "落在基準與樂觀情境的現金流價值之間", d(B_, "基準") + "、" + d(A_, "樂觀")
        return "比樂觀情境的現金流價值還高", d(A_, "樂觀")

    def core(self, sec1, banner, obs, why, watch, scen_note=""):
        """v2.0 樣板：圖 1 改回答「現價相當於模型的哪一個情境」，舊圖 1（量換低）改叫圖 1b；重點觀察第 2 點改成看多／看空的理由，最後一點是最需要觀察。"""
        un, px, U = self.unit, self.px, self.U
        pos, pos2 = self.pos()
        A_, B_, C_ = self.dcfS
        both = "兩個方法都低於現價" if max(self.tp_dcf, self.tp_cadj) < px else "兩個方法都高於現價" if min(self.tp_dcf, self.tp_cadj) > px else "兩個方法一高一低"
        ways = [("現金流折現：樂觀情境", A_), ("現金流折現：基準情境", B_), ("現金流折現：保守情境", C_), ("同業比較", self.tp_cadj), ("模型目標價（加權）", self.tp)]
        c0 = card("c0", "圖 1｜本頁最重要的一張", "現在的股價，相當於模型的哪一個情境？",
                  f"<b>現價 {fmt(px, self.pd)} {un}{pos}（{pos2}）。</b>同業比較是 {fmt(self.tp_cadj, self.pd)} {un}，{both}；加權目標價 {fmt(self.tp, self.pd)}（{spct(self.up)}），{self.rate}。{scen_note}",
                  hbar_chart(ways, un, colors=[RCOL[rating(U(v))] for _, v in ways], ref=(px, f"現價 {fmt(px, self.pd)}"), ml=260),
                  "三個情境的現金流折現是各情境 12 個月後的每股價值；同業比較是同業倍數（含歷史相對倍數調整）乘上本公司的前瞻獲利或淨值。長條顏色＝該數字對現價的評等。", f"Val!B{self.dcfS_row}:D{self.dcfS_row}；Val 目標價區。")
        if min(A_, B_, C_) == 0:
            c0 = c0.replace("0.000", "0")
        i = sec1.index('id="c1"'); ic = sec1.rfind("<", 0, i)
        tail = re.sub(r">圖 1(｜本頁最重要的一張)?<", ">圖 1b<", sec1[ic:], count=1)
        sec1 = sec1[:ic] + c0 + tail
        wta = getattr(self, "tp_wta", None)
        extra = f"三個情境的量都下修是 {fmt(wta, 0)} {un}（{rating(U(wta))}）。" if wta and not self.noalt and rating(U(wta)) != self.rate else ""
        banner2, n = re.subn(r"把量換成資料中心層[^。]*。", f"現價{pos}。" + extra, banner, count=1)
        self._core = True
        if not n:
            banner2 = banner.replace("</p>", f"現價{pos}。</p>", 1)
        word = "看多" if self.up > 0.25 else "看空" if self.up < -0.25 else "中立"
        o_why = f"<b>為什麼{word}：{why}</b>現價{pos}（{pos2}）；同業比較 {fmt(self.tp_cadj, self.pd)} {un}，{both}。"
        keep = [o for o in obs[1:] if not o.startswith(("<b>量換低", "<b>這一檔沒有「量換低」", "<b>量。"))][:2]
        return sec1, banner2, [obs[0], o_why] + keep + [f"<b>最需要觀察：</b>{watch}"]

    def std_banner(self, name, key=""):
        px = self.px
        both = "都低於現價" if max(self.tp_dcf, self.tp_cadj) < px else "都高於現價" if min(self.tp_dcf, self.tp_cadj) > px else "一高一低"
        return (f"<p>{name}現價 {fmt(px, self.pd)} {self.unit}（{self.px_date}），模型加權目標價 <b>{fmt(self.tp, self.pd)} {self.unit}（{spct(self.up)}）</b>，{self.rate}。現金流折現 {fmt(self.tp_dcf, self.pd)}、同業比較 {fmt(self.tp_cadj, self.pd)}，{both}。"
                + ("" if self.noalt else f"把量換成資料中心層較低的讀數是 {fmt(self.tp_alt, self.pd)} {self.unit}，{'仍' if self.rate_alt == self.rate else '變成'}{self.rate_alt}" + (f"；三個情境都下修是 {fmt(self.tp_wta, 0)} {self.unit}，{rating(self.U(self.tp_wta))}" if getattr(self, "tp_wta", None) and rating(self.U(self.tp_wta)) != self.rate_alt else "") + "。") + f"{key}</p>")

    def std_obs(self, more):
        o1 = f"<b>評等：{self.rate}。</b>加權目標價 {fmt(self.tp, self.pd)} {self.unit}，比現價{'低' if self.up < 0 else '高'} {pct(abs(self.up), 1)}。{self.boundary_sentence()}"
        if self.rate_alt == self.rate:
            o2 = f"<b>量換低，評等不變。</b>改用資料中心層讀數，目標價 {fmt(self.tp_alt, self.pd)} {self.unit}（{spct(self.alt_d)}），比現價{'低' if self.up_alt < 0 else '高'} {pct(abs(self.up_alt), 1)}，仍是{self.rate_alt}。"
        else:
            o2 = f"<b>量換低，評等會變。</b>改用資料中心層讀數，目標價 {fmt(self.tp_alt, self.pd)} {self.unit}（{spct(self.alt_d)}），比現價{'低' if self.up_alt < 0 else '高'} {pct(abs(self.up_alt), 1)}，由{self.rate}變成{self.rate_alt}。"
        if self.noalt:
            o2 = f"<b>這一檔沒有「量換低」的讀法。</b>{self.why_noalt}。"
            if getattr(self, "vol_txt", None):
                o2 = f"<b>量。</b>{self.vol_txt.split('這兩項')[0]}"
        w = getattr(self, "tp_wta", None)
        if w and rating(self.U(w)) != self.rate_alt:
            o2 = o2.replace("量換低，評等不變。", "量換低，評等看下修幾個情境。") + f"三個情境都下修的讀法是 {fmt(w, 0)} {self.unit}（{spct(self.U(w))}），{rating(self.U(w))}。"
        return [o1, o2] + list(more)

    def eps_take(self):
        """圖 5 重點句（依數字產生）。"""
        A, B, Cc = self.eps3()
        g = [self.calc("圖5", f"基準每股盈餘 {2026 + i} 年增", B[i + 1] / B[i] - 1, f"PL 摘要 EPS FY{2026 + i} ÷ FY{2025 + i} − 1") for i in range(4)]
        self.eA, self.eB, self.eC = A, B, Cc
        gs = lambda k: f"（{spct(g[k], 0)}）" if B[k] > 0 and B[k + 1] > 0 else "（前一年或當年為虧損，不列年增）"
        return (f"基準情境：2025 年 {fmt(B[0], self.ed)} → 2026 年 {fmt(B[1], self.ed)}{gs(0)}→ 2027 年 {fmt(B[2], self.ed)}{gs(1)}→ 2028 年 <b>{fmt(B[3], self.ed)} {self.unit}</b>{gs(2)}→ 2029 年 {fmt(B[4], self.ed)}{gs(3)}。"
                f"2028 年樂觀 {fmt(A[3], self.ed)}、保守 {fmt(Cc[3], self.ed)} {self.unit}。" + self._bbc_eps(B, Cc))

    def _bbc_eps(self, B, Cc):
        if self.noalt or not (B[4] < Cc[4] - 1e-9) or B[3] < Cc[3] - 1e-9:
            return ""
        self.base_below_cons = True
        return f"2029 年基準（{fmt(B[4], self.ed)}）低於保守（{fmt(Cc[4], self.ed)}）：下修後基準的 \u20602029 年顆數係數低於保守情境原本的設定（本頁推論），保守情境目前不是下檔情境。"

    def dcf_last(self):
        """DCF 頁明確期的最後一個會計年度（讀表頭）。"""
        ys = [int(m_.group(1)) for d in self.idx["DCF"].values() for v in d.values() if isinstance(v, str) and (m_ := re.match(r"\s*FY(20\d\d)", v))]
        return max(ys) if ys else 2032

    def est_note(self):
        if self.na == 2:
            try:
                a_, c_ = self.summ("表5", "A", "營收")[2], self.summ("表5", "C", "營收")[2]
                same27 = abs(a_ - c_) < 1e-9 * max(1, abs(a_))
            except Exception:
                same27 = None
            if same27 is False:
                return "2026 年是已公布的實績（三情境相同）；2027 年起三個情境就分開（2027 年各情境的設定見模型說明頁），本圖畫的是基準情境。"
        return "2026 年是已公布的實績，2027 年是錨點年（三情境相同），2028 年起依情境預估。" if self.na == 2 else "2026 年是錨點年（已公布各季實績＋其餘季度的指引、估計或推導），2027 年起是基準情境預估。" if self.fyfmt else "2026 年含已公布各季與第四季估計，2027 年起是基準情境預估。"

    def eps3(self):
        if not hasattr(self, "_eps3"):
            self._eps3 = tuple(self.summ("圖5", s_, "EPS") for s_ in "ABC")
        return self._eps3

    def recon_row(self, fig, label_prefix, name, d=1, unit=None, pctv=False):
        """Recon 一列（對照值 B、模型基準 E、差距 F）→ 表 7 的一列。"""
        j = self.r("Recon", label_prefix)
        v = self.N(fig, f"{name} 對照值", "Recon", f"B{j}"); mv = self.N(fig, f"{name} 模型基準", "Recon", f"E{j}"); df = self.N(fig, f"{name} 差距（基準）", "Recon", f"F{j}")
        u = self.unit if unit is None else unit
        f = (lambda x: pct(x, d)) if pctv else (lambda x: f"{fmt(x, d)} {u}".strip())
        self.rr = getattr(self, "rr", {}); self.rr[name] = (v, mv, df)
        return [name, f(mv), f(v), f"模型{'高' if df > 0 else '低'} {pct(abs(df), 0)}" if not pctv else f"模型{'高' if df > 0 else '低'} {fmt(abs(df) * 100, 1)} 個百分點"]

    # ── 同業共識的日期 ──
    def peer_src(self):
        """同業表「來源」欄 → 一句話：共識每股盈餘是哪一天的、哪幾家較舊。
        倍數真的是舊前瞻倍數按股價換算、或讀不出日期時回傳空字串（頁上照舊寫「較早的前瞻每股盈餘」）。"""
        try:
            p0, p1 = self.r("Val", f"同業與前瞻 {self.PX}"), self.r("Val", f"同業前瞻 {self.PX} 中位數")
            ref = datetime.date.fromisoformat(self.px_date)
        except (AssertionError, ValueError):
            return ""
        ds, gd, old, guide, nod = [], [], [], [], []
        for j in range(p0 + 1, p1):
            if not isinstance(self.raw("Val", f"C{j}"), float):
                continue
            nm = re.sub(r"[（(].*", "", str(self.raw("Val", f"A{j}"))).strip()
            e = re.sub(r"（[^（）]*v0\.[\d.]+ 為[^（）]*）", "", str(self.raw("Val", f"E{j}")))
            e = re.split(r"〔每週換價|；取代前版|。?前版沿用|；前一版|；v0\.\d+\.\d+ [為用]", e)[0]
            for k in re.findall(r"In 頁 (\w+)", e):   # 每股盈餘放在輸入頁的，讀那一列的來源欄
                if self.has("In", k, exact=True):
                    e = " ".join(str(self.raw("In", f"{c}{self.r('In', k, exact=True)}") or "") for c in "BGH") + "；" + e
            if re.search(r"(EPS|每股盈餘)[^；，]{0,6}不變|換算到|Forward P", e):
                return ""
            x = re.sub(r"收盤 ?20\d\d-\d\d-\d\d|20\d\d-\d\d-\d\d ?(?:收盤|起|止)|（20\d\d-\d\d-\d\d 止）", "", e)
            m = (re.search(r"(20\d\d)-(\d\d)-(\d\d)", x) or re.search(r"(20\d\d) 年 (\d{1,2}) 月 (\d{1,2}) 日", x) or re.search(r"/(20\d\d)(\d\d)(\d\d)_", x))
            d = datetime.date(*map(int, m.groups())) if m else None
            if not d and (q := re.search(r"(?<!\d)(\d\d)-(\d\d) 財報後", x)):
                d = datetime.date(ref.year, int(q[1]), int(q[2]))
            nm = (" " if nm[0].isascii() else "") + nm + (" " if nm[-1].isascii() else "")
            by_guide = bool(re.search(r"指引中|公司指引 \d|公司展望|公司 [\d-]+ 上修[^；]*展望", x))
            if by_guide:
                guide.append(nm)
            if not d:
                nod.append((nm, "財報後" in x)); continue
            ds.append(d)
            if re.search(r"早於[^；。]{0,14}財報|財報前", x) or (ref - d).days > 60:
                old.append((nm, d)); ds.pop()
            elif by_guide:   # 依公司指引推估的另列，不算進共識日期區間
                gd.append(ds.pop())
        ds = ds or gd
        if not ds:
            return ""
        z = lambda d: f"{d.month} 月 {d.day} 日"
        a, b = min(ds), max(ds)
        s = ("共識是 " if old or nod else "各家共識是 ") + (z(a) if a == b else f"{z(a)}到 {z(b)}") + "的資料"
        if old:
            s += "；較舊的是" + "、".join(f"{n.rstrip()}（{z(d)}）" for n, d in old)
        if guide:
            s += "；" + "、".join(guide) + "依公司指引或展望推估"
        if nod:
            for k, tx in ((True, "只註明是財報後的共識"), (False, "模型沒有註明日期")):
                g = [n for n, a_ in nod if a_ == k]
                s += "；" + "、".join(g) + tx if g else ""
        return re.sub(r" ?([；、]) ?", r"\1", s)

    # ── 收尾 ──
    def finish(self, title, sub_extra, banner, tiles, obs, body, argv):
        len_check(banner, obs)
        assert not re.search(r"[a-z]+_[a-z]", re.sub(r"<[^>]+>", "", banner))
        navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
        sub = f"個股閱讀頁 v1.0（從底層資料重做）｜模型 {self.ver}｜現價日 {self.px_date}｜{sub_extra}"
        fsrc = "".join(f"、{x}" for x in getattr(self, "foot_src", ()))   # 本頁另讀的其他活頁簿（預設無）
        fnote = getattr(self, "foot_note", "")   # 個股設定 foot_note：非模型輸出的外部數字說明（預設無，頁尾照舊）
        foot = (f"資料：{self.wb.rel}（個股模型計算程式的輸出）{fsrc}。" + (f"{fnote}；其餘數字由程式自上述資料讀出或換算，沒有手寫" if fnote else "本頁所有數字由程式自上述資料讀出或換算，沒有手寫") + "；標「本頁計算」者為讀出後的加減乘除，標「推論」者未經模型重跑。"
                "本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果，不含流通量與時點的判斷。") + (getattr(self, "foot_extra", "") if "情境定義見頁尾" in banner + body + "".join(obs) else "")
        banner, body = self.yfix(banner), self.yfix(body); obs = [self.yfix(x) for x in obs]
        if getattr(self, "_core", False):
            body = re.sub(r"圖 1(?![\dbｂ｜])", "圖 1b", body)
        if self.noalt:
            body = re.sub(r"「資料中心層讀數」＝[^。]*。", "", body).replace("Coord 兩讀數目標價；", "").replace("Coord 部署 GW 對照列；", "").replace("把量換低、把關鍵假設換掉，評等會變嗎？", "上游市場的量變了、關鍵假設換掉，評等會變嗎？" if getattr(self, "vol_txt", None) else "把關鍵假設換掉，評等會變嗎？")
        if self.noadj:
            body = body.replace("目標倍數＝同業中位數 × 歷史倍數調整（本公司十年倍數 ÷ 同業十年倍數）。", "目標倍數＝同業中位數（" + getattr(self, "noadj_why2", "本公司歷史倍數的有效年數不足") + "，不做歷史倍數調整）。")
            body = re.sub(r" × 歷史倍數調整 1\.00 × ", " × ", body); body = re.sub(r"；不調整是 [\d.,]+ (美元|元|韓元|日圓)。權重", "。權重", body)
        if "較早的前瞻每股盈餘" in body and (ps := self.peer_src()):   # 同業共識已更新的檔：寫出日期並點名較舊的
            for a_, b_ in (("（倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變）", f"（倍數＝這一天的收盤 ÷ 未來 12 個月共識每股盈餘；{ps}）"),
                           ("（用較早的前瞻每股盈餘按股價變動換算）", f"（收盤；{ps}）"),
                           ("同業倍數是用較早的前瞻每股盈餘按股價變動換算。預設：下次全面更新時重抓。", f"同業倍數已改用最新收盤，{ps}。預設：下次全面更新時" + ("先補較舊的那幾家。" if "較舊的是" in ps else "重抓共識目標價。"))):
                body = body.replace(a_, b_)
        for e in lib.LEDGER:
            e["label"] = self.yfix(e["label"])
            if self.yo and str(e.get("source", "")).startswith("本頁計算"):
                e["source"] = re.sub(r"FY(20\d\d)", lambda m_: f"FY{int(m_.group(1)) + self.yo}", e["source"])
            if isinstance(e.get("value"), str):
                e["value"] = self.yfix(e["value"])
        out = page(title, sub, self.rate, banner, tiles, obs, navs, body, foot)
        open(argv[1], "w").write(out)
        lib.write_ledger(argv[2])
        print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))

    def std_tiles(self):
        t = [("現價", fmt(self.px, self.pd), self.unit, f"{self.px_date} 收盤"), ("加權目標價", fmt(self.tp, self.pd), self.unit, f"上檔 {spct(self.up)}"),
             ("現金流折現", fmt(self.tp_dcf, self.pd), self.unit, spct(self.calc("橫幅", "現金流折現相對現價", self.U(self.tp_dcf), "現金流折現目標價 ÷ 現價 − 1"), 0)),
             (("同業比較", fmt(self.tp_cadj, self.pd), self.unit, "沒有歷史倍數調整") if self.noadj else ("同業比較（加調整）", fmt(self.tp_cadj, self.pd), self.unit, f"不調整 {fmt(self.tp_craw, self.pd)} {self.unit}")),
             ("量換低後的目標價", fmt(self.tp_alt, self.pd), self.unit, f"{spct(self.up_alt)}｜{self.rate_alt}")]
        if self.noalt:
            t = t[:-1]
        if self.up_b:
            t.append((f"變成{self.up_b[0]}的目標價", fmt(self.up_b[1], self.pd), self.unit, f"還差 {pct(self.up_b[1] / self.tp - 1, 1)}"))
        return t
