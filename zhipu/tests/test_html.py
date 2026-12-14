"""HTML 一頁摘要（dist/）的一致性與離線測試（Z5；以 OpenAI v0.6 S6 版改寫）。

1. HTML 每個帶 data-ref 的數字（含 SVG 標籤）＝ engine（pycel）以同一情境重算的 Excel 值：
   顯示文字＝同一格式化規則的結果，data-v 與 engine 值相對誤差 ≤1e-9（文字值完全相同）。
2. HTML 無任何外部引用（http://、https://、//cdn、@import、url(、src=、href= 外部）。
3. dist 的 xlsx 與 model/CURRENT 位元組相同；HTML 只有一份且對應現行版本。
4. 文字敘述中的定性主張（每年差額皆為負、四個翻轉點差額≈0、2030 前不需外部資金等）與 Excel 一致。
"""
from __future__ import annotations

import ast
import hashlib
import math
import re
import sys
from html.parser import HTMLParser
from pathlib import Path

import pytest

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO))
sys.path.insert(0, str(REPO / "tools"))
from build_html import YEARS, Locator, fmt, load_scenarios, resolve_overrides  # noqa: E402
from engine import Engine, current_model_path  # noqa: E402

MODEL = current_model_path()
STAMP = MODEL.name.split("_")[0]
VER = re.search(r"_v([\d.]+)\.xlsx$", MODEL.name).group(1).replace(".", "_")
HTML = REPO / "dist" / f"{STAMP}_智譜收支模型_v{VER}.html"   # v0.1.6：一頁摘要改稱「收支模型」（命名對齊 MiniMax）
XLSX = REPO / "dist" / f"{STAMP}_智譜個股模型_v{VER}.xlsx"
HTML13 = REPO / "dist" / f"{STAMP}_智譜個股模型_v{VER}.html"   # 版面 v1.3 頁（tools/build_html_v13.py；v0.1.5 稱「個股頁」，v0.1.6 起「個股模型」）


class _Collect(HTMLParser):
    """收集帶 data-ref 的元素與其直接文字（略過 SVG <title> 子元素）。"""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.items, self.stack = [], []

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if "data-ref" in a:
            self.stack.append([tag, a, [], 0])
        elif self.stack:
            if tag == "title":
                self.stack[-1][3] += 1
            self.stack[-1].append(None)

    def handle_endtag(self, tag):
        if not self.stack:
            return
        top = self.stack[-1]
        if tag == top[0] and len(top) == 4:
            self.items.append((top[1], "".join(top[2]).strip()))
            self.stack.pop()
        elif len(top) > 4:
            top.pop()
            if tag == "title":
                top[3] -= 1

    def handle_data(self, data):
        if self.stack and self.stack[-1][3] == 0:
            self.stack[-1][2].append(data)


def _year(a):
    y = a.get("data-y")
    if y is None:
        return None
    return int(y) if y.isdigit() else y


@pytest.fixture(scope="module")
def page() -> str:
    assert HTML.exists(), f"找不到 {HTML}（請執行 python3 tools/build_html.py）"
    return HTML.read_text(encoding="utf-8")


@pytest.fixture(scope="module")
def items(page):
    p = _Collect()
    p.feed(page)
    assert p.items, "HTML 內沒有任何 data-ref 數字"
    return p.items


@pytest.fixture(scope="module")
def engine():
    return Engine(MODEL)


@pytest.fixture(scope="module")
def loc():
    return Locator(MODEL)


def _scenario_values(engine, loc, sc, keys):
    """在情境 sc 下讀 keys（(ref, year)）的 engine 值；結束後還原輸入。"""
    ov = resolve_overrides(sc, loc)
    orig = {k: engine.get(*loc.locate(k)[:2]) for k in ov}
    try:
        for k, v in ov.items():
            engine.set_key(k, v)
        out = {}
        for ref, y in keys:
            sheet, coord, _ = loc.locate(ref, y)
            out[(ref, y)] = engine.get(sheet, coord)
        return out
    finally:
        for k, v in orig.items():
            engine.set_key(k, v)


def test_html_numbers_match_excel(items, engine, loc):
    by_sc: dict[str, set] = {}
    for a, _ in items:
        by_sc.setdefault(a["data-sc"], set()).add((a["data-ref"], _year(a)))
    vals = {sc: _scenario_values(engine, loc, sc, keys) for sc, keys in by_sc.items()}
    bad, n = [], 0
    for a, text in items:
        y = _year(a)
        e = vals[a["data-sc"]][(a["data-ref"], y)]
        n += 1
        want = fmt(e, a["data-fmt"])
        dv = ast.literal_eval(a["data-v"])
        if isinstance(e, str) or isinstance(dv, str):
            ok_v = dv == e
        else:
            ok_v = math.isclose(float(dv), float(e), rel_tol=1e-9, abs_tol=1e-12)
        if text != want or not ok_v:
            bad.append((a["data-sc"], a["data-ref"], y, text, want, dv, e))
    print(f"HTML 數字比對：{n} 個（情境 {len(by_sc)} 個）")
    assert not bad, f"{len(bad)} 個不符（情境, 來源, 年, HTML, Excel 格式化, data-v, engine）：{bad[:15]}"


def test_all_scenarios_rendered(items):
    used = {a["data-sc"] for a, _ in items}
    assert set(load_scenarios()["scenarios"]) == used


def test_no_external_references(page):
    lower = page.lower()
    for pat in ("http://", "https://", "//cdn", "@import", "url(", "<script", "<link", "<img", "<iframe"):
        assert pat not in lower, f"HTML 含外部引用或外部資源標記：{pat}"
    assert not re.search(r'\b(src|href)\s*=\s*"(?!#)', page), "HTML 含 src／href 外部連結"


def test_required_sections(page):
    """chat 端要求的各節都在。"""
    for h in ("命題與一句話結論（兩種讀法）", "主要風險／與實際觀察的落差", "市值對照", "與 OpenAI v0.6.2 並排（美元）", "2028 年後不再收斂", "可信度低", "僅供參考"):
        assert h in page, f"缺少：{h}"
    assert "優於 OpenAI" not in page, "第①節不得出現『優於 OpenAI』之類讀法（Z5b V7）"
    for sid in ("SRC_ZP_540", "SRC_ZP_458", "SRC_ZP_810", "SRC_ZP_219", "SRC_ZP_220", "Compute G129"):
        assert sid in page, f"主要風險一節缺少來源 {sid}"


def test_dist_xlsx_is_current_model():
    assert XLSX.exists()
    h = lambda p: hashlib.sha256(p.read_bytes()).hexdigest()  # noqa: E731
    assert h(XLSX) == h(MODEL)
    others = [p.name for p in (REPO / "dist").glob("*.html") if p not in (HTML, HTML13)]
    assert not others, f"dist 有非現行版本的 HTML：{others}"


def test_narrative_claims(engine, loc):
    """HTML 文字中的定性主張（r2：招股章程 P1 後）。"""
    gap = engine.get_name("COST_PropGap_VR")
    assert all(g < 0 for g in gap), "『2025–2030 每一年都還沒覆蓋全成本』不成立"
    assert gap[5] < gap[4] and all(g < 0 for g in gap[3:]), "『2028 年後不再收斂』不成立"
    cum = engine.get_name("FND_ExtNeedCum")
    # v0.1.9（TK 改讀文字資料庫）：基準不再出現外部資金需求（v0.1.8 為 2030 年 7.5 億）；原斷言 cum[5] > 0 有意識改為 == 0，現金仍須為正
    assert cum[5] == 0 and all(c == 0 for c in cum[1:]) and min(engine.get_name("FND_CashEnd")[1:]) > 0, "『基準 2026–2030 不需外部資金、現金為正』不成立"
    assert engine.get_name("CHK_Errors") == 0
    g30 = lambda sc: _scenario_values(engine, loc, sc, [("COST_PropGap_VR", 2030)])[("COST_PropGap_VR", 2030)]  # noqa: E731
    c30 = lambda sc: _scenario_values(engine, loc, sc, [("FND_ExtNeedCum", 2030)])[("FND_ExtNeedCum", 2030)]  # noqa: E731
    for sc in ("flip_rdfee", "flip_util"):
        assert abs(g30(sc)) < 1, f"{sc}：2030 差額不≈0"
    # v0.1.9：基準累計外部資金需求已為 0，三個命題 2 翻轉情境（flip_*_ext）移除；改驗：基準本身 2030 累計外部資金需求 0
    assert abs(c30("base")) < 1e-9, "基準 2030 累計外部資金需求不為 0"
    # 命題 2 的翻轉點（往變差方向）：在翻轉值上 2030 累計外部資金需求剛好由 0 轉正（容差 1 億），且翻轉值落在基準的變差一側
    for sc in ("flip_rdfee_ext", "flip_mgm_ext", "flip_px_ext", "flip_rd_ext"):
        assert 0 <= c30(sc) < 1, f"{sc}：翻轉值上 2030 累計外部資金需求應剛轉正（0–1 億）"
    # 翻轉值在基準的「變差」一側，且再往變差方向多走一點（5% 區間寬度）時累計外部資金需求 > 0；往改善方向少走一點時為 0
    worse = {"flip_rdfee_ext": ("INP_137", +1), "flip_mgm_ext": ("INP_136", +1), "flip_px_ext": ("INP_100", +1), "flip_rd_ext": ("INP_110", -1)}
    for sc, (key, sign) in worse.items():
        ov = resolve_overrides(sc, loc)
        base_v = engine.get(*loc.locate(key)[:2])
        fv = ov[key]
        if key == "INP_110":
            assert fv > 0.30 - 1e-9 and fv < base_v, f"{sc}：翻轉值 {fv} 應高於 1H26 的 30% 且低於已開啟路徑的基準 0.5"
            step = 0.01        # 開啟路徑後，目標高於翻轉值＝變差
        else:
            assert fv > base_v, f"{sc}：翻轉值 {fv} 應在基準 {base_v} 的變差一側（較大）"
            step = 0.01
        orig = {k: engine.get(*loc.locate(k)[:2]) for k in ov}
        try:
            for k, v in ov.items():
                engine.set_key(k, v)
            engine.set_key(key, fv + step)
            beyond = engine.get_name("FND_ExtNeedCum")[5]
            engine.set_key(key, fv - step)
            before = engine.get_name("FND_ExtNeedCum")[5]
        finally:
            for k, v in orig.items():
                engine.set_key(k, v)
        assert beyond > 0, f"{sc}：翻轉值再往變差方向 0.01，2030 累計外部資金需求應 > 0（{beyond}）"
        assert before == 0, f"{sc}：翻轉值往改善方向 0.01，應為 0（{before}）"
    assert abs(g30("px_m25") - gap[5]) < 1e-6, "『每 GW 價格降 25% 時 2030 差額與基準相同（租價下限）』不成立"
    assert g30("task_hi") < 0, "『2H26 任務數成長取高仍不轉正』不成立"
    assert abs(g30("eta_old") - gap[5]) < 1e-6, "『η 新舊兩法的命題結果相同』不成立"
    eta = engine.get_name("CMP_Eta1H26")
    assert 1 < eta < 9, "『η 已由約 9.5 降到約 3.9（仍 >1）』不成立"
    ratio = engine.get_name("COST_PropRev_VR_USD")[5] / engine.get_name("OAI_COST_PropRev_VR")[5]
    assert 7 < ratio < 13, f"『智譜每 VR 等值 GW 營收約為 OpenAI 的 10 倍』不成立（{ratio:.1f}）"


def test_v13_page_numbers_match_excel(engine, loc):
    """v0.1.5 個股頁（版面 v1.3）：每個 data-ref 數字同樣以 engine 比對（與一頁摘要同一套規則）。"""
    assert HTML13.exists(), f"找不到 {HTML13}（請執行 python3 tools/build_html_v13.py）"
    p = _Collect()
    p.feed(HTML13.read_text(encoding="utf-8"))
    assert len(p.items) >= 100
    test_html_numbers_match_excel(p.items, engine, loc)
