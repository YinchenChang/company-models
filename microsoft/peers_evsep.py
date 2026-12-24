"""Oracle、Salesforce 的 NTM EV／EBITDA：分離淨負債換價（2026-12-25，v0.4.0；microsoft/ 與 amazon/ 兩個模型共用，兩檔倍數必然相同）。

為什麼要分離：Oracle 淨負債占企業價值約四分之一，直接用股價比縮放倍數會把負債也一起縮，得到偏低的倍數。
作法：EV（最新）＝報價日 EV＋報價日市值 ×（最新收盤 ÷ 報價日收盤 − 1）；倍數＝錨點倍數 × EV（最新）÷ EV（錨點日）。
錨點倍數與報價日的 EV、市值、收盤取自 microsoft/data/peers_px1120_20261120.json 與 peers_px1113_20261113.json（microsoft/px1120_peers.py 產生）。
"""
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools", "weekly_px"))
import hook as _wpx  # noqa: E402

IDS = {"ORCL": "val.peer.sw.orcl", "CRM": "val.peer.sw.crm"}
_J = lambda f: json.load(open(os.path.join(ROOT, "microsoft", "data", f), encoding="utf-8"))["items"]


def ntm(ticker):
    """最新收盤下的 NTM EV／EBITDA（四捨五入到小數兩位，與 build_microsoft.py 的企業軟體組相同）。"""
    i = IDS[ticker]
    anchor = _J("peers_px1120_20261120.json")[i]["new"]
    r = _wpx.ratio(ticker)
    if r == 1.0:
        return anchor
    c0 = _J("peers_px1113_20261113.json")[i]["closeOld"]
    ev0, mc0 = {"ORCL": (566120.0, 434050.0), "CRM": (214520.0, 823.0 * c0)}[ticker]     # US$M；與 px1120_peers.py SEP 相同
    c20 = _wpx._anchor()[ticker]
    return round(anchor * (ev0 + mc0 * (c20 * r / c0 - 1)) / (ev0 + mc0 * (c20 / c0 - 1)), 2)


def ant_tp():
    """本專案自己的 Anthropic 目標價（12 個月後）：讀 anthropic/dist 現行成品 Val 頁「加權目標價」。只作並列，不進主值。"""
    import glob
    import tempfile
    import openpyxl
    f = sorted(glob.glob(os.path.join(ROOT, "anthropic", "dist", "*.xlsx")))[-1]
    s = os.stat(f)
    cache = os.path.join(tempfile.gettempdir(), f"msft_amzn_ant_tp_{s.st_size}_{int(s.st_mtime)}.txt")
    if os.path.exists(cache):
        t = open(cache).read().strip()
        if t:
            return float(t)
    v = None
    for rw in openpyxl.load_workbook(f, data_only=True, read_only=True)["Val"].iter_rows(min_row=1, max_row=40, max_col=3, values_only=True):
        if str(rw[0] or "").startswith("加權目標價"):
            v = rw[2]
            break
    assert isinstance(v, (int, float)), "anthropic/dist 找不到加權目標價"
    tmp = f"{cache}.{os.getpid()}"
    open(tmp, "w").write(repr(round(v, 4)))
    os.replace(tmp, cache)
    return round(v, 4)
