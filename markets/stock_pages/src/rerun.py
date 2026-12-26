"""另行試算：把模型輸入頁的某幾格換掉、整本重算，讀出目標價，存成 reruns.json，讓閱讀頁讀數字而不是手寫。

用法（repo 根目錄；模型換版後重跑一次，再出頁）：python3 markets/stock_pages/src/rerun.py [資料夾…]（不給＝CASES 全部）
只讀各公司 dist 的現行活頁簿，用 tools/textdb/engine.py 重算，不改任何模型檔。每檔先用未改動的輸入重算一次，必須等於活頁簿的目標價才存。
頁面用 load(資料夾, 現行目標價) 讀；存檔時的目標價和現行不同就要求重跑。"""
import glob, json, os, sys

HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(os.path.dirname(os.path.dirname(HERE)))
FILE = os.path.join(HERE, "reruns.json")
_ALL3 = lambda k, v: {f"{k}_{s}": v for s in "ABC"}
_GW26 = lambda g: {"itc_26": g("In", "E5") * g("Coord", "B48") / g("Coord", "B47")}   # 2026 年部署量改用 Siliconomics 層級值（20.2 GW），份額隨之重新校準
# 資料夾 → (目標價格位, {代號: {輸入鍵: 新值} 或 讀格函式 → {輸入鍵: 新值}})
CASES = {
    "tsmc": (("Val", "B144"), {"gm62": {"gm28_B": .62, "gm29_B": .62}, "fx": {"fx": 33.1}, "fx_gm62": {"fx": 33.1, "gm28_B": .62, "gm29_B": .62},
                                  # 2027 年非 AI 成長：zero＝全年等於第四季指引年化（53.3 × 4）；ref＝年化的 1.095 倍（模型原本的定法，AI 部分改小後沒有重新反推）
                                  "na_zero": lambda g: _ALL3("na27", (53.3 * 4 - g("PL", "F5")) / g("PL", "B6") - 1), "na_ref": lambda g: _ALL3("na27", (53.3 * 4 * 1.095 - g("PL", "F5")) / g("PL", "B6") - 1)}),
    "emc": (("Val", "B118"), {"lo": {"pp_28": .90, "pp_29": .85}, "flat": {"pp_28": 1.10, "pp_29": 1.10},
                                  "gw26": _GW26}),
    "victory_giant": (("Val", "B39"), {"gw26": _GW26}),
    "tuc": (("Val", "B37"), {"pp_lo": {"pp_27": .97, "pp_28": .90, "pp_29": .85}}),   # 售價指數三年都走模型的低值
    "wiwynn": (("Val", "B39"), {"notilt": {"asic_mix": 0}}),   # 份額不隨客戶自研晶片放大
    "auras": (("Val", "B39"), {"noA": {"tp_wA": 0, "tp_wB": .5 / .7, "tp_wC": .2 / .7}}),   # 不給樂觀情境權重，其餘兩個照原比例
}


def cell(a):
    from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
    c, r = coordinate_from_string(a); return column_index_from_string(c), r


class Trial:
    def __init__(self, path):
        sys.path.insert(0, os.path.join(ROOT, "tools/textdb")); import engine
        self.b = engine.Book(path, cached=False); self.base = dict(self.b.cells)
        self.row = {v: r for (sh, c, r), v in self.base.items() if sh == "In" and c == 1 and isinstance(v, str)}

    def run(self, over, want):
        """over＝{In 頁鍵: 新值}；want＝[(頁, 格)]，回傳各格重算後的值。"""
        b = self.b; b.cells = dict(self.base); b.val.clear(); b.busy.clear()
        for k, v in over.items():
            assert ("In", 5, self.row[k]) in b.cells, k
            b.cells[("In", 5, self.row[k])] = float(v)
        return [b.get(s, *cell(a)) for s, a in want]


def load(f, tp, judge=None):
    d = json.load(open(FILE, encoding="utf-8")).get(f, {})
    ok = bool(d) and abs(d["base"] / tp - 1) < 1e-6
    msg = f"另行試算（reruns.json）是目標價 {d.get('base', 0):,.2f} 時算的，現在是 {tp:,.2f}，要重跑 rerun.py {f}"
    if judge:
        judge(ok, msg)
    else:
        assert ok, msg
    return d["cases"]


def main():
    out = json.load(open(FILE, encoding="utf-8")) if os.path.exists(FILE) else {}
    import openpyxl
    for f in sys.argv[1:] or CASES:
        (sh, a), cs = CASES[f]; p = sorted(glob.glob(os.path.join(ROOT, f, "dist/*.xlsx")))[-1]
        G = lambda s, c, W=openpyxl.load_workbook(p, data_only=True): W[s][c].value
        cs = {k: o(G) if callable(o) else o for k, o in cs.items()}   # 需要讀現行格才能算出新值的案例寫成函式
        want = [(sh, a)] + ([("Val", x) for x in ("B141", "B142", "B88", "C83", "C85", "C86", "C87")] if f == "tsmc" else [("PL", x) for x in ("E9", "F9")] if f == "emc" else [])
        now = openpyxl.load_workbook(p, data_only=True)[sh][a].value; T = Trial(p); base = T.run({}, want)
        assert abs(base[0] / now - 1) < 1e-9, (f, base[0], now)

        def pack(v, over):
            r = {"tp": v[0], "over": over}
            if f == "tsmc":   # 同業剔除格芯：中位數改用其餘四家
                g = sorted(v[4:]); r["tp_xg"] = .5 * v[1] + .5 * v[2] * (g[1] + g[2]) / 2 / v[3]
            if f == "emc":   # 需求 ÷ 產能上限：2027 年（三情境相同）、2028 年樂觀情境
                r["ut27"], r["utA28"] = v[1:3]
            return r
        out[f] = {"model": os.path.basename(p), "base": now, "cases": {"base": pack(base, {}), **{k: pack(T.run(o, want), o) for k, o in cs.items()}}}
        for k, r in out[f]["cases"].items():
            print(f, k, {x: round(y, 3) for x, y in r.items() if x != "over"})
    json.dump(out, open(FILE, "w", encoding="utf-8"), ensure_ascii=False, indent=1)


if __name__ == "__main__":
    main()
