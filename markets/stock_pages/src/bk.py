"""各自寫一支程式的個股（樣板與硬體個股不同）共用的小工具：按列標籤找資料、登錄數字。
資料只來自 company-models 的個股模型活頁簿（計算程式輸出）與價格檔。不讀任何舊 HTML、html.json、版面程式。"""
import re, sys, csv, json
import lib
from lib import *
from stocklib import *

rspan = lambda r: f'<span style="color:{RCOL[r]};font-weight:650">{r}</span>'


class K:
    def __init__(self, P, relglob):
        self.P, self.wb = P, WB(P, relglob)
        self.idx = {}
        for (sh, cell), v in self.wb.cells.items():
            mm = re.match(r"([A-Z]+)(\d+)$", cell)
            self.idx.setdefault(sh, {}).setdefault(int(mm.group(2)), {})[mm.group(1)] = v

    def raw(self, sheet, cell):
        return self.wb.raw(sheet, cell)

    def r(self, sheet, label, nth=0, exact=False, after=0, before=10 ** 9, col="A"):
        hits = []
        for i in sorted(self.idx[sheet]):
            if after < i < before:
                a = self.idx[sheet][i].get(col)
                if isinstance(a, str) and ((a.strip() == label) if exact else a.strip().startswith(label)):
                    hits.append(i)
        assert len(hits) > nth, (sheet, label, nth, hits)
        return hits[nth]

    def N(self, fig, label, sheet, cell):
        return self.wb.n(fig, label, sheet, cell)

    def S(self, fig, label, sheet, cell):
        return self.wb.s(fig, label, sheet, cell)

    def row(self, fig, label, sheet, r, cols, names=None):
        return [(self.N(fig, f"{label} {names[i] if names else c}", sheet, f"{c}{r}") if isinstance(self.raw(sheet, f"{c}{r}"), float) else None) for i, c in enumerate(cols)]

    def calc(self, fig, label, v, how):
        return reg(self.P, fig, label, v, "本頁計算：" + how)

    def checks(self, fig="表9"):
        """各頁以「檢查／核對」開頭的列（不含標明應為 1 的）：回傳 (格數, 不為 0 的清單)。"""
        n, bad = 0, []
        for sh in sorted(self.idx):
            for j, d in sorted(self.idx[sh].items()):
                a = d.get("A")
                if isinstance(a, str) and a.strip().startswith(("檢查", "核對")) and "應為 1" not in a:
                    for c, v in sorted(d.items()):
                        if c != "A" and isinstance(v, float):
                            n += 1
                            if abs(v) > 0.01:
                                bad.append((sh, f"{c}{j}", a.strip(), v))
        return self.calc(fig, "核對格數", float(n), "各頁以「檢查／核對」開頭的列（不含應為 1 的），數值格計數"), bad


def latest_px(P, code):
    for r in csv.reader(open(REPO + "/markets/prices/closes_latest.csv")):
        if r and r[0] == code:
            return reg(P, "橫幅", f"{code} 最新收盤", float(r[3]), f"markets/prices/closes_latest.csv {code}"), r[2]
    return None, None


def F(v, d=1):
    return "—" if v is None else fmt(v, d)
