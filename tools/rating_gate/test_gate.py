"""評等檢查關卡的必測案例。用法：python3 tools/rating_gate/test_gate.py（或 pytest）"""
import copy, os, tempfile

import facts as X
import gate as G

# Anthropic v0.2.6 當時的數字（固定下來，模型日後改版也照樣測）
ANT = dict(key="anthropic", map="AI 算力地圖", folder="anthropic", name="Anthropic", px=155.07, px_date="2026-12-18", tp=93.05, rating="放空", model_date="2026-12-18",
           rev={2025: 4.6, 2026: 53.4, 2027: 88.8}, fy=2026, g_model=0.663, g_act=11.6 / 0.787 - 1, g_src="FY2026 第 2 季年增，實績", runrate=67.2, runrate_q="FY2026Q3",
           m_act=None, m_model=None, dcf=None, comp=None, sh_jump=[],
           drivers=[dict(key="api_gn_2027", name="API 任務數成長率（不含價格）", tag="Analogy", kind="營收", swing=None, flip=[], borrowed=True, src="OpenAI v0.6 INP_034（0.45）")])
NORMAL = dict(ANT, key="normal", name="一般個股", px=100.0, tp=60.0, rating="放空", rev={2025: 100, 2026: 120, 2027: 138}, g_model=0.15, g_act=0.20, runrate=None, runrate_q=None, dcf=55.0, comp=65.0,
              drivers=[dict(key="g_27", name="營收年增 2027", tag="Assumed", kind="營收", swing=0.2, flip=["低"], borrowed=False, src="")])
SPLIT = [("2026-11-27", 5.0)]
REF = {"2026-11-20": 899.0, "2026-12-23": 1130.0}


def test_anthropic_borrowed_growth_blocked():
    c, why = G.check_assumption(ANT)
    assert c == G.BLOCK and "api_gn_2027" in why and "借用或類比" in why, why
    assert G.check_method(ANT)[0] == G.BLOCK


def test_anthropic_model_in_repo_blocked():
    f = X.all_facts(["anthropic"])[0]
    if "v0.2.6" in f["file"]:      # 改版後由上面的固定數字把關
        c, why = G.check_assumption(f)
        assert c == G.BLOCK and "api_gn_2027" in why, why


def test_same_model_with_own_growth_passes():
    f = copy.deepcopy(ANT)
    f.update(g_act=0.8)      # 成長假設與公司實績相近時，同一個借來的輸入不該被攔
    assert G.check_assumption(f)[0] == G.OK


def test_nachi_presplit_price_blocked():
    f = dict(NORMAL, px=4495.0, px_date="2026-11-20", tp=8381.17, model_date="2026-11-20", rating="強力買進")
    c, why = G.check_basis(f, REF, SPLIT)
    assert c == G.BLOCK and "一拆5" in why, why


def test_nachi_after_split_passes():
    f = dict(NORMAL, px=1117.0, px_date="2026-12-21", tp=1752.88, model_date="2026-12-18", rating="強力買進")
    assert G.check_basis(f, REF, SPLIT) == (G.OK, "")


def _list(rows):
    with tempfile.NamedTemporaryFile("w", suffix=".csv", delete=False, encoding="utf-8") as fh:
        fh.write("代號,現價,價格上限\n" + "\n".join(rows) + "\n")
    try:
        return G.check_list(fh.name)
    finally:
        os.unlink(fh.name)


def test_list_mode():
    assert _list(["6474 JP,4495,6705"]) == 1
    assert _list(["6474 JP,1130,1341"]) == 0


def test_normal_stock_passes():
    assert G.check_assumption(NORMAL)[0] == G.OK
    assert G.check_basis(NORMAL, {"2026-12-23": 104.0}, [])[0] == G.OK
    assert G.check_method(NORMAL)[0] == G.OK


def test_own_history_analogy_is_not_borrowed():
    assert not X.is_borrowed("Analogy", "公司構成比推得 FY2022 0%、FY2023 +11%")
    assert X.is_borrowed("Analogy", "OpenAI v0.6 INP_034（0.45）") and X.is_borrowed("Assumed", "沿用台積電個股模型")


def test_one_off_and_acquisition_removed():
    f = {x["key"]: x for x in X.all_facts(["amphenol", "physical_ai/ocado"])}
    if f["amphenol"]["fy"] == 2026:
        assert f["amphenol"]["g_act"] == 0.38
    if f["physical_ai/ocado"]["fy"] == 2026:
        assert G.check_assumption(f["physical_ai/ocado"])[0] != G.BLOCK


def test_missing_data_is_not_a_pass():
    f = dict(NORMAL, g_act=None, dcf=None, comp=None)
    assert G.check_assumption(f)[0] == G.NA and G.check_method(f)[0] == G.NA and G.check_basis(f, None, [])[0] == G.NA


if __name__ == "__main__":
    for k, v in list(globals().items()):
        if k.startswith("test_"):
            v(); print("通過", k)
