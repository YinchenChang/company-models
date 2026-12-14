#!/usr/bin/env python3
"""敏感度快照防呆：業務主因表的低／高案例不可以全部等於基準。

2026-12-13 的教訓：輸入改由 CSV 擁有後，kaori、vrt 的敏感度覆寫被輸入表蓋掉，所有案例的目標價都等於基準，
而快照程式照常跑完、既有核對也沒攔到。這支程式只做一件事：讀各模型的 sens.json，
「biz」底下每個主因的低／高案例目標價若都與基準相同（差距不超過 1e-9 × max(1, |基準|)），這個主因算「沒有反應」；
一個模型有四成以上的主因沒有反應就報錯。正常情況最多約一成五（2026-12-13 全庫 44 個模型：最高 vrt 3／20）；
被蓋掉時是 kaori 18／28、vrt 17／20。

用法：python3 tools/weekly_px/check_sens_flat.py [資料夾…]（不給就掃 */sens.json）；有問題結束碼 1。
掃全庫時若能檢查的模型不到 MIN_MODELS 個（快照格式改了、讀不到），也算失敗，避免這支程式自己靜默失效。
"""
import glob
import json
import os
import sys

LIMIT = 0.4      # 沒有反應的主因占比門檻
MIN_MODELS = 30  # 掃全庫時至少要能檢查這麼多個模型（2026-12-13 是 44 個）
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def tps(o):
    """走訪 biz 區塊，收集每個案例的 tp。"""
    if isinstance(o, dict):
        if isinstance(o.get("tp"), (int, float)):
            yield o["tp"]
        for v in o.values():
            yield from tps(v)
    elif isinstance(o, list):
        for v in o:
            yield from tps(v)


def main():
    dirs = sys.argv[1:] or sorted(os.path.dirname(p) for p in glob.glob(os.path.join(ROOT, "*", "sens.json")))
    bad, n = [], 0
    for d in dirs:
        p = os.path.join(d, "sens.json")
        if not os.path.exists(p):
            continue
        js = json.load(open(p, encoding="utf-8"))
        base = (js.get("_base") or js.get("base") or {}).get("tp")
        biz = js.get("biz", {})
        if not isinstance(base, (int, float)) or not isinstance(biz, dict):
            continue
        keys = [(k, list(tps(v))) for k, v in biz.items()]
        keys = [(k, c) for k, c in keys if c]
        if len(keys) < 3:
            continue
        n += 1
        flat = [k for k, c in keys if all(abs(t - base) <= 1e-9 * max(1.0, abs(base)) for t in c)]
        if len(flat) / len(keys) >= LIMIT:
            bad.append(f"{os.path.basename(d)}：{len(keys)} 個主因裡有 {len(flat)} 個的低／高案例目標價都等於基準（{', '.join(flat[:6])}…）")
    print(f"敏感度快照防呆：檢查 {n} 個模型；四成以上主因沒有反應的 {len(bad)} 個")
    for b in bad:
        print("  SENS_FLAT_FAIL", b)
    if not sys.argv[1:] and n < MIN_MODELS:
        print(f"  SENS_FLAT_FAIL 只檢查到 {n} 個模型（下限 {MIN_MODELS}）：sens.json 的格式可能改了")
        return 1
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
