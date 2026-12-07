#!/usr/bin/env python3
"""全批統一的市場輸入讀取（工作單 G14，2026-12-03）：收盤價、匯率、無風險利率。

個股建置程式不再把現價、匯率、rf 寫死在程式裡，改讀：
  data/px/closes_<日期>.csv            代號（資料庫代號，例 CRM、NAVER、SAP_DE）、Yahoo 代號、幣別、價格日、收盤價、來源、備註；匯率列代號為 FX_<幣對>
  data/market_params_<日期>.json       各市場 10 年期公債殖利率（rf）與日期、來源、標記

用法（在個股建置程式內；本檔只用標準函式庫）：
    import importlib.util, os
    _p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "data", "tools", "px.py")
    _s = importlib.util.spec_from_file_location("swai_px", _p); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
    c = PX.close("CRM")          # {'close': 192.369995, 'date': '2026-12-02', 'currency': 'USD', 'source': ..., 'note': ...}
    f = PX.fx("USDJPY")          # {'rate': 160.710007, 'date': '2026-12-02', 'unit': 'JPY per USD', ...}
    r = PX.rf("US")              # {'value': 0.0508, 'date': '2026-12-02', 'source': ..., 'tag': 'Verified', ...}
    PX.DATE                      # '20261202'（預設讀最新一份；環境變數 SWAI_PX_DATE 可指定）

換價時只要新增一份 closes_<新日期>.csv（與 market_params_<新日期>.json）再重建，不必改各公司程式。
找不到代號時直接報錯，不猜、不沿用舊價。
"""
import csv
import glob
import json
import os
import re

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.dirname(HERE)                                  # software_ai/data/


def _latest(pattern, rx):
    ds = sorted(m.group(1) for m in (re.search(rx, os.path.basename(p)) for p in glob.glob(os.path.join(DATA, pattern))) if m)
    if not ds:
        raise FileNotFoundError(f"找不到 {pattern}")
    return ds[-1]


DATE = os.environ.get("SWAI_PX_DATE") or _latest(os.path.join("px", "closes_*.csv"), r"closes_(\d{8})\.csv$")
CLOSES_FILE = os.path.join(DATA, "px", f"closes_{DATE}.csv")
PARAMS_FILE = os.path.join(DATA, f"market_params_{DATE}.json")
_rows = None
_params = None


def _load():
    global _rows
    if _rows is None:
        _rows = {r["代號"]: r for r in csv.DictReader(open(CLOSES_FILE, encoding="utf-8-sig"))}
    return _rows


def close(code):
    """資料庫代號的收盤。回傳 dict(close, date, currency, source, note, yahoo)。"""
    R = _load()
    if code not in R or code.startswith("FX_"):
        raise KeyError(f"{os.path.basename(CLOSES_FILE)} 沒有代號 {code}")
    r = R[code]
    return dict(close=float(r["收盤價"]), date=r["價格日"], currency=r["幣別"], source=r["來源"], note=r["備註"], yahoo=r["Yahoo 代號"])


def fx(pair):
    """匯率，例 fx('USDJPY') → 每 1 美元的日圓；fx('EURUSD') → 每 1 歐元的美元。回傳 dict(rate, date, unit, source)。"""
    R = _load()
    k = "FX_" + pair
    if k not in R:
        raise KeyError(f"{os.path.basename(CLOSES_FILE)} 沒有匯率 {pair}")
    r = R[k]
    return dict(rate=float(r["收盤價"]), date=r["價格日"], unit=r["幣別"], source=r["來源"])


def rf(region):
    """無風險利率（10 年期公債殖利率）。region：US、JP、KR、DE、CN、HK、UK（2026-12-07 起）。回傳 dict(value, date, source, second_source, tag, note)。"""
    global _params
    if _params is None:
        _params = json.load(open(PARAMS_FILE, encoding="utf-8"))
    if region not in _params["rf"]:
        raise KeyError(f"{os.path.basename(PARAMS_FILE)} 沒有 {region}")
    return dict(_params["rf"][region])


if __name__ == "__main__":
    import sys
    print("DATE", DATE)
    for c in sys.argv[1:]:
        print(c, fx(c[3:]) if c.startswith("FX_") else close(c))
