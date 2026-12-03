#!/usr/bin/env python3
"""由共用資料庫輸出（data/relmult_hist/out/kuaishou.json、peer_ps_20261127_kuaishou.json 與 peer_ps.d/20261127/kuaishou.csv）
整理出本模型讀取的 data/relmult_kuaishou.json 與 data/peer_ps_kuaishou.json。用法：python3 software_ai/kuaishou/prep_data_kuaishou.py"""
import csv, json, os
HERE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(HERE, "..", "data", "relmult_hist")
NAMES = {"META": ("Meta（META）", "US GAAP（美元，TTM 營收）", "社群與廣告"), "PINS": ("Pinterest（PINS）", "US GAAP（美元，TTM 營收）", "社群與廣告"),
         "RDDT": ("Reddit（RDDT）", "US GAAP（美元，TTM 營收）", "社群與廣告"), "TENCENT": ("騰訊（0700）", "IFRS（港元計價，營收人民幣；P/S 取資料商市值÷TTM 營收）", "中國網路平台"),
         "BIDU": ("百度（BIDU）", "US GAAP／IFRS（ADS 美元計價；P/S 取資料商市值÷TTM 營收）", "中國網路平台"), "WB": ("微博（WB）", "US GAAP（ADS 美元計價；P/S 取資料商市值÷TTM 營收）", "中國網路平台")}
rm = json.load(open(os.path.join(DB, "out", "kuaishou.json"), encoding="utf-8"))
json.dump(rm, open(os.path.join(HERE, "data", "relmult_kuaishou.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
ps = json.load(open(os.path.join(DB, "out", "peer_ps_20261127_kuaishou.json"), encoding="utf-8"))
G = ps["companies"]["kuaishou"]["groups"]["all"]
rows = {r["代號"]: r for r in csv.DictReader(open(os.path.join(DB, "peer_ps.d", "20261127", "kuaishou.csv"), encoding="utf-8-sig"))}
peers = {}
for tk in G["peers"]:
    r = rows[tk]
    nm, acct, grp = NAMES[tk]
    peers[tk] = {"name": nm, "ps": float(r["P/S"]), "d": r["價格日"], "acct": acct, "grp": grp, "q": r["TTM 營收季末"].split("（")[0]}
out = {"source": "software_ai/data/relmult_hist/peer_ps.d/20261127/kuaishou.csv → out/peer_ps_20261127_kuaishou.json（StockAnalysis 與第一批同業檔；Derived）", "as_of": ps["as_of"],
       "peer_median_ps": G["peer_median_ps"], "db_last_quarter": G["db_last_quarter"], "peers": peers,
       "own_ps": ps["companies"]["kuaishou"]["own_ps"], "stale": G["stale"]}
json.dump(out, open(os.path.join(HERE, "data", "peer_ps_kuaishou.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", out["peer_median_ps"], G["db_last_quarter"])
