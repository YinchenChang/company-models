#!/usr/bin/env python3
"""趨勢活頁簿檢查（三層共用）。規格：docs/plan/nomics趨勢圖規格.md。

用法：python3 tools/trend_charts/check_trend.py <趨勢活頁簿.xlsx> [--today YYYY-MM-DD] [--stale-months N] [--json out.json]
結束碼 1＝有 ERROR。--json 輸出 {"errors":[], "warns":[], "stale":{圖號: 文字}}，stale 供頁面顯示「資料已 N 個月未更新」。

檢查項：
 [1] 兩張表表頭齊全；圖數 3–5；圖號唯一；Trend 的圖號都在 Trend_Charts。
 [2] 原理類別 P／A／I 三類各至少一張；圖型、性質、標記皆為允許值。
 [3] 每一點有值、x、期間、單位、性質、標記、來源（非空）。
 [4] Analogy／Assumed 的點不得單獨成線：同序列須有區間低與區間高，或性質本身即區間／參照。
 [5] 實績、自揭的期間不得晚於今天（x 以年為單位的小數；例如 2026.75＝2026Q3 季末）。
 [6] 每張圖的「資料至」為 YYYY-MM；距今超過 --stale-months（預設 4）→ WARN 並列入 stale。
 [7] 每張圖至少 2 個可畫的點；讀數、標題、圖說非空。
 [8] 摘要必填且不超過 120 字（圖卡上最多三行；詳細說明放圖說，網頁折疊顯示）。
 [9] v2.0（有 Trend_Tables 表時）：圖剛好 5 張、表剛好 5 張；表號唯一；每張表有標題、屬性、摘要（≤120 字）、欄名（2–8 欄）、
     資料至（YYYY-MM）、圖說；每張表 2 列以上；每列有標記（允許值，可用「、」並列）與來源；超出欄名數的欄須空白；導讀不超過 150 字。
各層 build_trend 另以 --verify 把基準列逐點對回基準活頁簿（層級專屬，不在本程式）。
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from trend_svg import KINDS, TAGS, TYPES, load_trend  # noqa: E402


def check(path: str, today: dt.date, stale_months: int = 4) -> dict:
    E, Wn, stale = [], [], {}
    try:
        t = load_trend(path)
    except Exception as ex:  # 表頭或工作表缺漏
        return {"errors": [f"[1] 讀檔失敗：{ex}"], "warns": [], "stale": {}}
    ch = t["charts"]
    ids = [c["圖號"] for c in ch]
    if not 3 <= len(ch) <= 5:
        E.append(f"[1] 圖數 {len(ch)}，須為 3–5")
    if len(set(ids)) != len(ids):
        E.append("[1] 圖號重複")
    import openpyxl
    from trend_svg import POINT_COLS, POINT_OPT, _rows
    allp = _rows(openpyxl.load_workbook(path, data_only=True)["Trend"], POINT_COLS, POINT_OPT)
    for p in allp:
        if p["圖號"] not in ids:
            E.append(f"[1] Trend 有圖號 {p['圖號']} 不在 Trend_Charts")
            break
    cats = {str(c["原理類別"]).strip() for c in ch}
    for k in "PAI":
        if k not in cats:
            E.append(f"[2] 缺原理類別 {k} 的圖")
    ty = today.year + (today.timetuple().tm_yday / 366)
    for c in ch:
        cid = c["圖號"]
        if str(c["圖型"]).strip() not in TYPES:
            E.append(f"[2] {cid} 圖型 {c['圖型']} 不在 {TYPES}")
        for f in ("標題", "讀數", "圖說", "單位", "屬性"):
            if not str(c.get(f) or "").strip():
                E.append(f"[7] {cid} 缺「{f}」")
        summ = str(c.get("摘要") or "").strip()
        if not summ:
            E.append(f"[8] {cid} 缺「摘要」（圖卡上最多三行的白話說明；詳細限制放「圖說」，網頁上折疊）")
        elif len(summ) > 120:
            E.append(f"[8] {cid} 摘要 {len(summ)} 字，上限 120（約三行）")
        ok = 0
        by = {}
        for i, p in enumerate(c["points"], 1):
            tagp = f"{cid}／{p['序列']}／{p['期間']}"
            for f in ("序列", "期間", "單位", "性質", "標記", "來源"):
                if not str(p.get(f) or "").strip():
                    E.append(f"[3] {tagp} 缺「{f}」")
            if not isinstance(p["值"], (int, float)) or not isinstance(p["x"], (int, float)):
                E.append(f"[3] {tagp} 值或 x 不是數字")
                continue
            ok += 1
            if str(p.get("畫法") or "").strip() not in ("", "線", "柱", "堆疊柱") or str(p.get("軸") or "").strip() not in ("", "左", "右"):
                E.append(f"[2] {tagp} 畫法或軸的值不在允許範圍（畫法：線／柱／堆疊柱；軸：左／右）")
            if p["性質"] not in KINDS:
                E.append(f"[2] {tagp} 性質 {p['性質']} 不在 {KINDS}")
            if p["標記"] not in TAGS:
                E.append(f"[2] {tagp} 標記 {p['標記']} 不在 {TAGS}")
            if p["性質"] in ("實績", "自揭") and p["x"] > ty + 1e-9:
                E.append(f"[5] {tagp} 性質為{p['性質']}但期間晚於今天")
            if p["性質"] == "實績" and p["標記"] in ("Analogy", "Assumed"):
                E.append(f"[4] {tagp} 性質為實績但標記為 {p['標記']}")
            by.setdefault(p["序列"], []).append(p)
        for s, ps in by.items():
            weak = [p for p in ps if p["標記"] in ("Analogy", "Assumed") and p["性質"] == "基準"]
            kinds = {p["性質"] for p in ps}
            if weak and not ({"區間低", "區間高"} <= kinds):
                E.append(f"[4] {cid}／{s} 有 Analogy／Assumed 的基準點但沒有區間低與區間高")
        if ok < 2:
            E.append(f"[7] {cid} 可畫的點少於 2")
        asof = str(c.get("資料至") or "").strip()
        m = re.fullmatch(r"(\d{4})-(\d{2})", asof)
        if not m:
            E.append(f"[6] {cid}「資料至」須為 YYYY-MM，現為 {asof!r}")
        else:
            months = (today.year - int(m.group(1))) * 12 + today.month - int(m.group(2))
            if months < 0:
                E.append(f"[6] {cid}「資料至」{asof} 晚於今天")
            elif months > stale_months:
                Wn.append(f"[6] {cid} 資料至 {asof}，已 {months} 個月未更新")
                stale[cid] = f"（已 {months} 個月未更新）"
    tabs = t.get("tables") or []
    if tabs:
        if len(ch) != 5:
            E.append(f"[9] v2.0 圖數 {len(ch)}，須剛好 5")
        if len(tabs) != 5:
            E.append(f"[9] v2.0 表數 {len(tabs)}，須剛好 5")
        tids = [x["表號"] for x in tabs]
        if len(set(tids)) != len(tids) or set(tids) & set(ids):
            E.append("[9] 表號重複或與圖號重複")
        intro = str(t.get("meta", {}).get("導讀") or "").strip()
        if len(intro) > 150:
            E.append(f"[9] 導讀 {len(intro)} 字，上限 150")
        from trend_svg import NCELL
        for x in tabs:
            tid = x["表號"]
            for f in ("標題", "屬性", "圖說"):
                if not str(x.get(f) or "").strip():
                    E.append(f"[9] {tid} 缺「{f}」")
            summ = str(x.get("摘要") or "").strip()
            if not summ or len(summ) > 120:
                E.append(f"[9] {tid} 摘要須 1–120 字，現為 {len(summ)}")
            n = len([c for c in x["cols"] if c])
            if not 2 <= n <= NCELL or n != len(x["cols"]):
                E.append(f"[9] {tid} 欄名須 2–{NCELL} 欄且不得空白，現為 {x['cols']}")
            if len(x["rows"]) < 2:
                E.append(f"[9] {tid} 列數少於 2")
            for r in x["rows"]:
                tag = f"{tid}／第 {r['列序']} 列"
                tg = [z for z in str(r.get("標記") or "").split("、") if z]
                if not tg or any(z not in TAGS for z in tg):
                    E.append(f"[9] {tag} 標記 {r.get('標記')!r} 不在 {TAGS}")
                if not str(r.get("來源") or "").strip():
                    E.append(f"[9] {tag} 缺來源")
                for i in range(n + 1, NCELL + 1):
                    if str(r.get(f"欄{i}") or "").strip():
                        E.append(f"[9] {tag} 欄{i} 超出欄名數 {n}")
            asof = str(x.get("資料至") or "").strip()
            m = re.fullmatch(r"(\d{4})-(\d{2})", asof)
            if not m:
                E.append(f"[9] {tid}「資料至」須為 YYYY-MM，現為 {asof!r}")
            else:
                months = (today.year - int(m.group(1))) * 12 + today.month - int(m.group(2))
                if months < 0:
                    E.append(f"[9] {tid}「資料至」{asof} 晚於今天")
                elif months > stale_months:
                    Wn.append(f"[9] {tid} 資料至 {asof}，已 {months} 個月未更新")
                    stale[tid] = f"（已 {months} 個月未更新）"
    return {"errors": E, "warns": Wn, "stale": stale}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--today")
    ap.add_argument("--stale-months", type=int, default=4)
    ap.add_argument("--json")
    a = ap.parse_args()
    today = dt.date.fromisoformat(a.today) if a.today else dt.date.today()
    r = check(a.xlsx, today, a.stale_months)
    for w in r["warns"]:
        print("WARN ", w)
    for e in r["errors"]:
        print("ERROR", e)
    print(f"check_trend：{os.path.basename(a.xlsx)}｜ERROR {len(r['errors'])}｜WARN {len(r['warns'])}")
    if a.json:
        os.makedirs(os.path.dirname(os.path.abspath(a.json)), exist_ok=True)
        json.dump(r, open(a.json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    sys.exit(1 if r["errors"] else 0)


if __name__ == "__main__":
    main()
