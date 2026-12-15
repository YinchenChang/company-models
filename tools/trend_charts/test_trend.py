#!/usr/bin/env python3
"""自我測試：以內建假資料產生趨勢活頁簿 → 檢查 → 繪圖。用法：python3 tools/trend_charts/test_trend.py [輸出資料夾]"""
import datetime as dt, os, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from check_trend import check
from trend_svg import load_trend, render_band
from trend_xlsx import write_trend_xlsx

def fixture():
    ch = [
        dict(圖號="X1", 標題="線圖：實績接基準、帶區間？", 原理類別="P", 屬性="最重要", 圖型="line", 單位="GW", 讀數="45", 讀數說明="2026 年底", 資料至="2026-11", 圖說="測試用假資料。", 內頁錨點="#a", 摘要="年底存量逐年上升；虛線是基準。", 右軸單位="GW／年"),
        dict(圖號="X2", 標題="堆疊圖：含負值？", 原理類別="A", 屬性="最重要", 圖型="stack", 單位="$B", 讀數="185", 讀數說明="2026 缺口", 資料至="2026-11", 圖說="測試用假資料。", 內頁錨點="", 摘要="測試用摘要。"),
        dict(圖號="X3", 標題="對數線圖：自揭與參照？", 原理類別="I", 屬性="最需追蹤", 圖型="line-log", 單位="$/M", 讀數="1.96", 讀數說明="2026-09", 資料至="2026-11", 圖說="測試用假資料。", 內頁錨點="", 摘要="測試用摘要。"),
        dict(圖號="X4", 標題="柱狀圖：兩序列並排？", 原理類別="A", 屬性="最需追蹤", 圖型="bar", 單位="$B", 讀數="50", 讀數說明="2026Q3", 資料至="2026-10", 圖說="測試用假資料。", 內頁錨點="", 摘要="測試用摘要。"),
    ]
    P = []
    def add(c, s, per, x, v, u, k, tag, src="測試", axis="", draw="", lab=""):
        P.append(dict(圖號=c, 序列=s, 期間=per, x=x, 值=v, 單位=u, 性質=k, 標記=tag, 來源=src, 備註="", 軸=axis, 畫法=draw, 標籤=lab))
    for y, v in ((2024, 6.5), (2025, 25.6)): add("X1", "年底存量", str(y), y, v, "GW", "實績", "Verified")
    for y, v in ((2026, 45), (2027, 70), (2028, 100)):
        add("X1", "年底存量", str(y), y, v, "GW", "基準", "Assumed")
        add("X1", "年新增", str(y), y, v * .4, "GW／年", "基準", "Derived", axis="右", draw="柱", lab="是")
        add("X1", "年底存量", str(y), y, v * .8, "GW", "區間低", "Assumed"); add("X1", "年底存量", str(y), y, v * 1.15, "GW", "區間高", "Assumed")
    for y, a, b in ((2025, 300, -90), (2026, 500, 185), (2027, 700, 395)):
        add("X2", "自有資金", str(y), y, a, "$B", "實績" if y == 2025 else "基準", "Verified" if y == 2025 else "Derived")
        add("X2", "缺口", str(y), y, b, "$B", "實績" if y == 2025 else "基準", "Verified" if y == 2025 else "Derived")
    for x, v in ((2024.4, 5.0), (2025.6, 1.25), (2026.7, 1.96)): add("X3", "中階牌價", f"{int(x)}-{int(x%1*12)+1:02d}", x, v, "$/M", "自揭", "Interested-party")
    for x, v in ((2024.4, 30.0), (2025.6, 10.0), (2026.7, 10.0)): add("X3", "旗艦牌價", f"{int(x)}-{int(x%1*12)+1:02d}", x, v, "$/M", "實績", "Verified")
    for x, v in ((2025.0, 0.4), (2026.0, 0.1)): add("X3", "第三方指數", str(int(x)), x, v, "$/M", "參照", "Interested-party")
    for i, (q, a, b) in enumerate((("26Q1", 40, 30), ("26Q2", 45, 33), ("26Q3", 50, 36))):
        add("X4", "甲", q, 2026 + i / 4 + .25, a, "$B", "實績", "Verified"); add("X4", "乙", q, 2026 + i / 4 + .25, b, "$B", "實績", "Verified")
    return ch, P

def main():
    out = sys.argv[1] if len(sys.argv) > 1 else tempfile.mkdtemp()
    os.makedirs(out, exist_ok=True)
    ch, P = fixture()
    x = write_trend_xlsx(os.path.join(out, "fixture_Trend.xlsx"), "測試層", "（無）", ch, P)
    r = check(x, dt.date(2026, 12, 3))
    assert not r["errors"], r["errors"]
    # 反例：把一個實績點移到未來、刪掉區間 → 應各報一個 ERROR
    P2 = [dict(p) for p in P if p["性質"] not in ("區間低", "區間高")]
    P2[0]["x"] = 2031
    r2 = check(write_trend_xlsx(os.path.join(out, "bad_Trend.xlsx"), "測試層", "（無）", ch, P2), dt.date(2026, 12, 3))
    assert any(e.startswith("[5]") for e in r2["errors"]) and any(e.startswith("[4]") for e in r2["errors"]), r2
    h = render_band(load_trend(x), stale_note=r["stale"])
    assert h.count("<svg viewBox") == 8 and h.count("<details") == 4 and "NaN" not in h and "nan" not in h
    open(os.path.join(out, "fixture.html"), "w", encoding="utf-8").write("<!doctype html><meta charset='utf-8'><body style='margin:0;background:#fbfaf7'>" + h)
    # v2.0：五張圖＋五張表
    ch5 = ch + [dict(ch[3], 圖號="X5", 標題="第五張圖？")]
    P5 = P + [dict(p, 圖號="X5") for p in P if p["圖號"] == "X4"]
    tabs = [dict(表號=f"表{i}", 標題=f"測試表 {i}", 原理類別="A", 屬性="最重要", 摘要="測試用摘要。", 欄名="項目｜2025｜2026", 資料至="2026-11",
                 圖說="測試用說明。", 內頁錨點="") for i in range(1, 6)]
    rows = [dict(表號=f"表{i}", 列序=j, 欄1=f"列{j}", 欄2=1.5 * j, 欄3=12345.6 * j, 強調="是" if j == 1 else "", 標記="Verified、Derived",
                 來源="測試來源", 備註="") for i in range(1, 6) for j in (1, 2)]
    x5 = write_trend_xlsx(os.path.join(out, "fixture_v2_Trend.xlsx"), "測試層", "（無）", ch5, P5, tables=tabs, table_rows=rows, intro="測試導讀。")
    r5 = check(x5, dt.date(2026, 12, 3))
    assert not r5["errors"], r5["errors"]
    t5 = load_trend(x5)
    assert t5["meta"].get("導讀") == "測試導讀。" and len(t5["tables"]) == 5
    h5 = render_band(t5, stale_note=r5["stale"])
    assert h5.count("<table class='tb-t'>") == 5 and h5.count("<svg viewBox") == 10 and "12,346" in h5 and "測試導讀" in h5
    # 反例：只有四張表、一列缺來源 → ERROR
    r6 = check(write_trend_xlsx(os.path.join(out, "bad_v2_Trend.xlsx"), "測試層", "（無）", ch5, P5, tables=tabs[:4],
                                table_rows=[dict(r, 來源="") if k == 0 else r for k, r in enumerate(rows)]), dt.date(2026, 12, 3))
    assert any("表數 4" in e for e in r6["errors"]) and any("缺來源" in e for e in r6["errors"]), r6
    open(os.path.join(out, "fixture_v2.html"), "w", encoding="utf-8").write("<!doctype html><meta charset='utf-8'><body style='margin:0;background:#fbfaf7'>" + h5)
    print("test_trend OK →", out)

if __name__ == "__main__":
    main()
