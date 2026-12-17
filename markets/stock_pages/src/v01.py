"""v0.1 版樣板的個股（Sens 是「低／高：加權目標價、相對基準」兩張表；RevDCF 只有營收規模倍數）共用元件。
資料：company-models <公司>/dist 的個股模型活頁簿。不讀任何舊 HTML、html.json、版面程式。"""
from hwfam import *


class M2(M):
    one_note = "多數一次只改一項，標「組合案例」者是多個輸入同時改；"
    def _srows(self, biz=None):
        """Sens 兩張表的列：(名稱, 列號, 是否業務表)。"""
        out, isbiz = [], False
        for j in sorted(self.idx["Sens"]):
            d = self.idx["Sens"][j]; a = d.get("A")
            if isinstance(a, str) and a.strip().startswith(("業務主因", "經營輸入")):
                isbiz = True
            if isinstance(a, str) and isinstance(d.get("G"), float) and (isinstance(d.get("D"), float) or isinstance(d.get("F"), float)) and not a.strip().startswith(("檢查", "核對")):
                if biz is None or biz == isbiz:
                    out.append((a.strip(), j, isbiz))
        return out

    def tor_row(self, key):
        return None

    vol_keys = ()   # Sens 業務表裡代表「上游市場的量」的列（標籤開頭）

    def _volrow(self, key):
        for a, j, _ in self._srows(biz=True):
            if a.startswith(key):
                code = str(self.raw("Sens", f"B{j}")).split("：")[0].strip()
                ji = next(k for k in sorted(self.idx["In"]) if self.idx["In"][k].get("A") == code)
                nm = a.split("（")[0].replace(" 倍數", "").replace("2028–2029", "⁠2028–2029 年")
                lo = self.N("圖1", f"{nm} 低案倍數", "In", f"D{ji}"); hi = self.N("圖1", f"{nm} 高案倍數", "In", f"F{ji}")
                return nm, j, lo, hi
        raise KeyError(key)

    def auto_extra(self, n=2):
        out, used, vs = [], set(), []
        for key in self.vol_keys:
            nm, j, lo, hi = self._volrow(key); used.add(j)
            tl = self.N("圖1", f"量：{nm} 低案的加權目標價", "Sens", f"C{j}"); th = self.N("圖1", f"量：{nm} 高案的加權目標價", "Sens", f"E{j}")
            vs.append((nm, lo, hi, tl, th))
            out.append((f"量：{nm}低 {pct(1 - lo, 0)}", tl))
        if vs:
            nm, lo, hi, tl, th = max(vs, key=lambda x: x[4])
            out.append((f"量：{nm}高 {pct(hi - 1, 0)}", th))
            rl = [rating(self.U(x[3])) for x in vs]; rh = [rating(self.U(x[4])) for x in vs]
            self.vs = vs
            self.vol_txt = ("量往下，評等" + ("不變" if all(x == self.rate for x in rl) else "會變") + "：" + "；".join(f"{x[0]}低 {pct(1 - x[1], 0)}，目標價 {fmt(x[3], self.pd)} {self.unit}（{rating(self.U(x[3]))}）" for x in vs) + "。"
                            + "量往上：" + "；".join(f"{x[0]}高 {pct(x[2] - 1, 0)}，{fmt(x[4], self.pd)} {self.unit}（{rating(self.U(x[4]))}）" for x in vs) + "。這兩項一次只動一項，是模型自訂的測試幅度（假設）。")
        cand = []
        for a, j, _ in self._srows(biz=True):
            if j in used:
                continue
            for c, side in (("D", "低案"), ("F", "高案")):
                v = self.raw("Sens", f"{c}{j}")
                if isinstance(v, float) and abs(v) > 1e-9:
                    cand.append((abs(v), a, j, c, side))
        for _, a, j, c, side in sorted(cand, reverse=True)[:n]:
            tc = "C" if c == "D" else "E"
            a_ = re.sub(r"（.*", "", a)
            out.append((f"營運單項：{a_}（{side if c != 'D' or isinstance(self.raw('Sens', f'F{j}'), float) else '組合案例'}）", self.N("圖1", f"營運單項：{a_}（{side}）的加權目標價", "Sens", f"{tc}{j}")))
        return out

    def vol_sentence(self):
        return getattr(self, "vol_txt", None) or super().vol_sentence()

    def sec_recon(self, extra_rows=(), extra_cards=""):
        rows, txt = list(extra_rows), []
        for j in sorted(self.idx["Recon"]):
            a = self.idx["Recon"][j].get("A")
            mt = re.match(r"FY(20\d\d) (EPS|營收) vs (.+)", a) if isinstance(a, str) else None
            if mt and all(isinstance(self.raw("Recon", f"{c}{j}"), float) for c in "BCD"):
                ry, what, nm = mt.group(1), {"EPS": "每股盈餘", "營收": "營收"}[mt.group(2)], re.sub(r"（同上）", "", mt.group(3)).strip()
                nm = re.sub(r"（時報資訊.*?）", "", nm)
                mv = self.N("表6", f"⁡{ry} 年{what} 模型基準 對 {nm}", "Recon", f"B{j}"); v = self.N("表6", f"⁡{ry} 年{what} 對照值 {nm}", "Recon", f"C{j}"); d = self.N("表6", f"⁡{ry} 年{what} 差距 {nm}", "Recon", f"D{j}")
                u = self.unit if what == "每股盈餘" else self.munit
                rows.append([f"⁡{ry} 年{what}（基準）對 {nm}", f"{fmt(mv, 1)} {u}", f"{fmt(v, 1)} {u}", f"模型{'高' if d > 0 else '低'} {pct(abs(d), 0)}"])
                if what == "每股盈餘":
                    txt.append(f"⁡{ry} 年比{nm}{'高' if d > 0 else '低'} {pct(abs(d), 0)}")
        h = super().sec_recon(rows, extra_cards)
        if txt:
            k = f"{self.why_noalt}。"
            assert k in h
            h = h.replace(k, k + "每股盈餘和外部比（模型基準）：" + "、".join(txt) + "（各只有一個來源）。", 1)
        return h

    def sec_sens(self, eps_note=""):
        tv = []
        for a, j, _ in self._srows():
            lo = self.N("圖3", f"{a} 低案 相對基準", "Sens", f"D{j}") if isinstance(self.raw("Sens", f"D{j}"), float) else None
            hi = self.N("圖3", f"{a} 高案 相對基準", "Sens", f"F{j}") if isinstance(self.raw("Sens", f"F{j}"), float) else None
            jc_ = min([i for i, d_ in self.idx["Sens"].items() if isinstance(d_.get("A"), str) and d_["A"].strip().startswith("組合案例")] + [10 ** 9])
            tv.append((a + ("［組合案例：多個輸入同時改，不分低高］" if j > jc_ else ""), lo, hi))
        tv.sort(key=lambda x: -max(abs(x[1] or 0), abs(x[2] or 0)))
        self.tv, self.te = tv, []
        f2 = lambda x: "／".join(spct(v) for v in x[1:] if v is not None)
        c3 = card("c3", "圖 3", "哪幾項最能推動目標價？",
                  f"影響最大的是<b>{tv[0][0]}</b>（{f2(tv[0])}），其次 {tv[1][0]}（{f2(tv[1])}）、{tv[2][0]}（{f2(tv[2])}）。{self.boundary_sentence()}",
                  tornado(tv[:8]),
                  f"多數項目一次只改一項、其餘不動，整本重算；標「組合案例」的是多個輸入同時改，權重類是直接換算。圖上是影響最大的 8 項（共 {len(tv)} 項，含估值參數與營運輸入）；括號內兩個數字依序是低案／高案，指輸入值的低與高，不代表目標價的低與高。模型沒有另列營運假設對每股盈餘的敏感度表。",
                  "Sens 兩張表的「低：相對基準」「高：相對基準」欄。")
        return sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3

    def sec_rev(self):
        N, r = self.N, self.r
        j = r("RevDCF", "營收規模倍數")
        ir = N("表4", "現價隱含的營收規模倍數", "RevDCF", f"B{j}")
        je = r("RevDCF", "企業價值")
        ev_i = N("表4", "現價隱含的企業價值", "RevDCF", f"B{je}"); ev_m = N("表4", "模型基準的企業價值", "RevDCF", f"C{je}")
        iev = self.calc("表4", "現價隱含企業價值 ÷ 模型", ev_i / ev_m, f"RevDCF!B{je} ÷ C{je}")
        rows = [[f"企業價值（{self.munit}）", fmt(ev_m, 1), fmt(ev_i, 1)], ["⁡2027 年起每年營收的倍數", "1 倍", f"{fmt(ir, 2)} 倍"]]
        for lab, nm, isp in (("FY2027 營收（", f"⁡2027 年營收（{self.munit}）", False), ("FY2029 營收（", f"⁡2029 年營收（{self.munit}）", False), ("現價隱含終值 EV／EBITDA", "另一種算法（明確期現金流不變、只調終值）：終值的企業價值 ÷ 稅前息前折舊攤銷前利益（倍）", False)):
            if self.has("RevDCF", lab):
                jj = r("RevDCF", lab)
                rows.append([nm, fmt(N("表4", f"{nm} 模型", "RevDCF", f"C{jj}"), 1), fmt(N("表4", f"{nm} 現價隱含", "RevDCF", f"B{jj}"), 1)])
        self.ir, self.iev, self.rev_bound, self.rev_span = ir, iev, False, "2027–2032"
        t4 = card("t4", "表 4", "股價要成立，營收要是模型的幾倍？",
                  f"現價比基準情境的現金流折現{'高' if iev > 1 else '低'}：現價隱含的企業價值是模型的 <b>{fmt(iev, 2)} 倍</b>。換成營收來說，⁡2027 年起每年營收要是模型基準的 <b>{fmt(ir, 2)} 倍</b>（利益率等其他條件不變）。",
                  table(["項目", "模型基準", "現價隱含"], rows),
                  "這個模型的反向檢驗以營收規模為主（表中標「另一種算法」的列除外）：把 ⁡2027 年起各年營收同乘一個倍數，求現金流折現等於現價。只看現金流折現那一半、只看基準情境。", "RevDCF 各列。")
        return sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4


class WPG(M2):
    """大聯大：三情境完整損益區塊（沒有另列標準損益表）；同業比較＝本益比法與股價淨值比法各半。"""
    summ_span = 27
    conv_note = " 年沿用長期假設（營收年增率與營業利益率固定）。2025 年的稅前利益、業外、所得稅與非控制權益是模型由淨利反推，股數由淨利 ÷ 每股盈餘推得，不是財報原列。"

    def auto_extra(self, n=2):
        N, r = self.N, self.r
        out = [("只看同業比較法（不計現金流折現）", self.tp_cadj)]
        for key, nm, col in (("DCF 權重 0.3", "現金流折現權重降到 30%", "C"), ("情境權重：全給保守", "三情境權重全給保守情境", "C"), ("營業利益率 FY2029–FY2032（長期）", "營運單項：長期營業利益率低案", "C"), ("記憶體產品線營收年增 FY2027", "營運單項：⁡2027 年記憶體營收年增低案", "C")):
            j = next(j for a, j, _ in self._srows() if a.startswith(key))
            lo = re.search(r"([−\-]?[\d.]+%)／", str(self.raw("Sens", f"B{j}")))
            out.append((nm + (f"（{lo.group(1)}）" if lo and nm.startswith("營運單項") else ""), N("圖1", nm + " 的加權目標價", "Sens", f"{col}{j}")))
        return out
    pl_src = "PL 三情境區塊的 EPS 列。"

    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        self.pl_t0 = self.r("PL", "情境 B（")
        self.noadj = True
        lab = str(self.raw("Val", f"A{self.r('Val', '市場共識目標價')}"))
        mt = re.search(r"單一券商：(\S+) (\d{4}-\d\d-\d\d)", lab)
        if mt:
            self.cons_nm, self.cons_date = f"{mt.group(1)}目標價", mt.group(2)

    def val_t3(self):
        N, S, r = self.N, self.S, self.r
        un = self.unit
        p0 = r("Val", "同業", exact=True); p1 = r("Val", "同業前瞻 P/E 中位數")
        peers = []
        for j in range(p0 + 1, p1):
            if isinstance(self.raw("Val", f"D{j}"), float):
                pe = N("表3", f"同業前瞻本益比 {j}", "Val", f"C{j}") if isinstance(self.raw("Val", f"C{j}"), float) else None
                peers.append((S("表3", f"同業 {j}", "Val", f"A{j}"), pe, N("表3", f"同業股價淨值比 {j}", "Val", f"D{j}")))
        self.peer_date = S("表3", "同業資料日", "Val", f"E{p0 + 1}")
        pem = N("表3", "同業前瞻本益比中位數", "Val", f"B{p1}"); pbm = N("表3", "同業股價淨值比中位數", "Val", f"B{r('Val', '同業 P/B 中位數')}")
        eps = N("表3", "12 個月後的前瞻每股盈餘（⁡2028 年，情境加權）", "Val", f"B{r('Val', '12 個月後的前瞻 EPS')}"); bv = N("表3", "目標時點每股淨值（情境加權）", "Val", f"B{r('Val', '目標時點每股淨值')}")
        vpe = N("表3", "同業比較：本益比法", "Val", f"B{r('Val', 'Comparable：P/E 法')}"); vpb = N("表3", "同業比較：股價淨值比法", "Val", f"B{r('Val', 'Comparable：P/B 法')}")
        npe = sum(1 for p in peers if p[1] is not None)
        self.t3x = (pem, pbm, eps, bv, vpe, vpb)
        rows = [[nm, "—" if pe is None else fmt(pe, 1), fmt(pb, 2)] for nm, pe, pb in peers] + [["中位數", fmt(pem, 1), fmt(pbm, 2)], [f"乘上的每股數字（{un}）", fmt(eps, 2), fmt(bv, 1)], [f"算出的每股價值（{un}）", fmt(vpe, 1), fmt(vpb, 1)]]
        return tcard("t3", "表 3", "同業比較：同業現在幾倍？",
                     f"同業比較法是兩個算法各半：<b>前瞻本益比 {fmt(pem, 1)} 倍</b>（{npe} 家中位數）× ⁡2028 年每股盈餘 {fmt(eps, 2)} {un}＝{fmt(vpe, 1)} {un}；<b>股價淨值比 {fmt(pbm, 2)} 倍</b>（{len(peers)} 家中位數）× 每股淨值 {fmt(bv, 1)} {un}＝{fmt(vpb, 1)} {un}；平均 {fmt(self.tp_cadj, self.pd)} {un}。模型沒有做歷史倍數調整（係數 1）。",
                     table(["公司", "前瞻本益比（倍）", "股價淨值比（倍）"], rows),
                     f"同業資料日 {self.peer_date}；倍數是用資料商頁面較早的數字按股價變動換算（假設共識每股盈餘不變）。每股盈餘與每股淨值都是三情境加權。兩個算法各半是假設。", "Val 同業表與同業比較各列。")

    def sec_val(self, extra_note=""):
        h = super().sec_val(extra_note)
        pem, pbm, eps, bv, vpe, vpb = self.t3x
        h, n = re.subn(r"同業比較：同業前瞻[^。]*。", f"同業比較：前瞻本益比法 {fmt(vpe, 1)} 與股價淨值比法 {fmt(vpb, 1)} {self.unit}各半（表 3）。", h)
        assert n == 1
        return h

    def sec_rev(self):
        N, r = self.N, self.r
        mm = N("表4", "模型 ⁡2027–2032 年平均營業利益率（基準）", "RevDCF", f"B{r('RevDCF', '模型：FY2027–FY2032 平均營業利益率')}")
        im = N("表4", "現價隱含的平均營業利益率", "RevDCF", f"B{r('RevDCF', '現價隱含的平均營業利益率')}")
        ir = N("表4", "現價隱含的營收倍數", "RevDCF", f"B{r('RevDCF', '現價隱含的營收倍數')}")
        iw = N("表4", "現價隱含的折現率", "RevDCF", f"B{r('RevDCF', '現價隱含的 WACC')}")
        iev = N("表4", "現價隱含企業價值 ÷ 模型", "RevDCF", f"B{r('RevDCF', 'EV 需放大為模型的倍數')}")
        self.ir, self.iev, self.im, self.mm, self.iw, self.rev_bound, self.rev_span = ir, iev, im, mm, iw, False, "2027–2032"
        rows = [["⁡2027–2032 年平均營業利益率", pct(mm, 2), pct(im, 2)], ["⁡2027 年起每年營收的倍數", "1 倍", f"{fmt(ir, 2)} 倍"], ["折現率", pct(self.wacc, 1), pct(iw, 1)], ["企業價值的倍數", "1 倍", f"{fmt(iev, 2)} 倍"]]
        t4 = card("t4", "表 4", "股價現在反映了什麼？",
                  f"現價比基準情境的現金流折現低。只動一項、其餘照基準，現價相當於：<b>⁡2027–2032 年平均營業利益率 {pct(im, 2)}（模型 {pct(mm, 2)}）</b>；或營收只有模型的 {fmt(ir, 2)} 倍；或折現率 {pct(iw, 1)}（模型 {pct(self.wacc, 1)}）。",
                  table(["一次只動一項", "模型基準", "現價隱含"], rows),
                  "把基準情境的現金流折現倒推到等於現價，一次只動一項。只看現金流折現那一半、只看基準情境。營業利益率是 ⁡2027–2032 年各年同加減；折現率由網格內插。", "RevDCF 各列；Val 折現率。")
        return sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

    def sec_recon(self, extra_rows=(), extra_cards=""):
        rows, txt = list(extra_rows), []
        for j in sorted(self.idx["Recon"]):
            a = self.idx["Recon"][j].get("A")
            mt = re.match(r"FY(20\d\d) EPS：本模型(?:情境 B)? ?對(.+?)（(\d{4}-\d\d-\d\d)）", a) if isinstance(a, str) else None
            if mt:
                ry, nm, dt = mt.groups()
                v = self.N("表6", f"⁡{ry} 年每股盈餘 對照值 {nm}", "Recon", f"B{j}"); mv = self.N("表6", f"⁡{ry} 年每股盈餘 模型基準（對 {nm}）", "Recon", f"C{j}")
                d = self.calc("表6", f"⁡{ry} 年每股盈餘 模型 ÷ {nm} − 1", mv / v - 1, f"Recon!C{j} ÷ B{j} − 1")
                rows.append([f"⁡{ry} 年每股盈餘（基準）對 {nm}（{dt}）", f"{fmt(mv, 2)} {self.unit}", f"{fmt(v, 2)} {self.unit}", f"模型{'高' if d > 0 else '低'} {pct(abs(d), 0)}"])
                if ry == "2027":
                    txt.append(f"比{nm}（{dt}）{'高' if d > 0 else '低'} {pct(abs(d), 0)}")
        h = M.sec_recon(self, rows, extra_cards)
        if txt:
            k = f"{self.why_noalt}。"
            assert k in h
            h = h.replace(k, k + "⁡2027 年每股盈餘（模型基準）" + "、".join(txt) + "；兩個來源的日期與假設不同。" + ("模型註記：摩根士丹利 2026-11-23 已再下修 2028 年每股盈餘約 25%（新值未取得）；表中用的是 2026-08-18 的舊值，2028 年的差距方向可能相反。" if any("下修 2028 EPS" in str(c.get("E", "")) for c in self.idx["Recon"].values()) else ""), 1)
        return h
