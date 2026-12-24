#!/usr/bin/env python3
"""美圖公司（港交所 1357）事實總帳：build_meitu.py 匯入本檔的半年序列（HDATA）、年度序列（YDATA）與 SINGLE；單獨執行時寫出 data/facts_meitu.csv。
金額百萬人民幣（IFRS，會計年度＝曆年；公告原文為人民幣千元，本檔除以 1,000），股數百萬股，股價港元，用戶百萬。擷取日 2026-12-21。
美圖只出半年報與年報：半年值 1H25、1H26 取中期業績公告（1H25 為 2026 中期公告的重列比較數，已扣除終止經營的美妝供應鏈業務）；2H25＝FY2025 − 1H25（Derived）。
標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
"""
import csv, datetime, importlib.util, json as _j, os

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
RET = "2026-12-21"
RET_MKT = "2026-12-21"
SLUG, CODE = "meitu", "MEITU"
_DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(_DATA, "tools", "px.py"))
PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXUSDHKD = PX.fx("USDHKD")
PXUSDCNY = PX.fx("USDCNY")
PXRF_HK_SHARED = PX.rf("HK")      # 共用利率檔的香港 10 年期（日期 2026-12-02，逾期）；本模型改用 2026-12-18 讀數，只寫進 in.csv
PXRF_CN = PX.rf("CN")
# 1357.HK 收盤：每週換價檔 data/px/closes_<日>.csv 沒有 MEITU 列，改讀本批收盤檔（Yahoo）；有 MEITU 列時優先用。建置時讀檔、不寫死。
CLOSES_EXTRA = "markets/invest_map/data/closes_extra_20261221_b2.csv"
try:
    _w = PX.close(CODE)
    PXC = {"close": _w["close"], "date": _w["date"], "source": f"software_ai/data/px/closes_{PX.DATE}.csv（{_w['source']}）"}
except KeyError:
    _rows = [r for r in csv.DictReader(open(os.path.join(ROOT, CLOSES_EXTRA), encoding="utf-8-sig")) if r["symbol"] == "1357.HK" and r["date"] <= PXUSDHKD["date"]]
    _last = max(_rows, key=lambda r: r["date"])
    PXC = {"close": round(float(_last["close"]), 4), "date": _last["date"], "source": f"{CLOSES_EXTRA}（Yahoo Finance 日線收盤 1357.HK，交易所當地日期）"}
assert PXC["date"] == PXUSDHKD["date"] == PXUSDCNY["date"], "股價與匯率收盤日不一致"
PXDATE = datetime.date.fromisoformat(PXC["date"])
FXH = PXUSDHKD["rate"] / PXUSDCNY["rate"]      # 1 人民幣折合港元
_OUT = os.path.join(_DATA, "relmult_hist", "out")
_RMJ = _j.load(open(os.path.join(_OUT, SLUG + ".json"), encoding="utf-8"))
RMG = dict(_RMJ["groups"]["all"], window=_RMJ.get("window"), method_version=_RMJ["method_version"])
_PSF = f"peer_ps_{PX.DATE}_{SLUG}.json"
_PSJ = _j.load(open(os.path.join(_OUT, _PSF), encoding="utf-8"))
_PG = _PSJ["companies"][SLUG]["groups"]["all"]
assert _PSJ["as_of"] == PXC["date"], "同業 P/S 資料日與現價日不一致"
_NAMES = {"KUAISHOU": ("快手（1024）", "IFRS（港元計價，營收人民幣；P/S 取市值÷TTM 營收）", "中國消費者 AI 應用與內容平台"),
          "TENCENT": ("騰訊（0700）", "IFRS（港元計價，營收人民幣；P/S 取市值÷TTM 營收）", "中國消費者網路平台"),
          "ADBE": ("Adobe（ADBE）", "US GAAP（美元）", "全球影像與設計訂閱軟體")}
_ROWS = {r["代號"]: r for r in csv.DictReader(open(os.path.join(_DATA, "relmult_hist", "peer_ps.d", PX.DATE, SLUG + ".csv"), encoding="utf-8-sig"))}
PSP = {"as_of": _PSJ["as_of"], "source": f"software_ai/data/relmult_hist/out/{_PSF}（{_PSJ['source']}）", "own_ps": _PSJ["companies"][SLUG]["own_ps"],
       "peer_median_ps": _PG["peer_median_ps"], "db_last_quarter": _PG["db_last_quarter"], "n_stale": _PG["n_stale"], "stale": _PG["stale"],
       "peers": {k: {"ps": v, "d": _PSJ["as_of"], "name": _NAMES[k][0], "acct": _NAMES[k][1], "grp": _NAMES[k][2], "q": _ROWS[k]["TTM 營收季末"].split("（")[0]} for k, v in _PG["peers"].items()}}

DOC = {
    "1H26": "https://corp-static.meitu.com/corp-new/20260826/2026 Interim Results Announcement (C).pdf",   # 2026 中期業績公告（2026-08-26）
    "FY25": "https://corp-static.meitu.com/corp-new/20260327/2026032700842.pdf",                        # 2025 年度業績公告（2026-03-27）
    "CB": "https://www.hkexnews.hk/listedco/listconews/sehk/2025/0520/2025052001408_c.pdf",              # 向阿里巴巴發行可換股債券公告（2025-05-20）
    "MR09": "https://stock.10jqka.com.cn/20261005/c680441746.shtml",                                      # 2026-09 證券變動月報表（轉載）
    "MR10": "https://www.caiwennews.com/article/1682835.shtml",                                           # 2026-10 證券變動月報表（轉載）
    "EM": "https://finance.eastmoney.com/a/202608263855020343.html",                                      # 1H26 業績報導（東方財富）
    "SA_STAT": "https://stockanalysis.com/quote/hkg/1357/statistics/",
    "YF": "https://finance.yahoo.com/quote/1357.HK/key-statistics/",
    "SA_FC": "https://stockanalysis.com/quote/hkg/1357/forecast/",
    "SA_FIN": "https://stockanalysis.com/quote/hkg/1357/financials/",
    "TE_HK": "https://tradingeconomics.com/hong-kong/government-bond-yield",
}
HS = ["1H25", "2H25", "1H26"]
SRC_H = {"1H25": DOC["1H26"], "2H25": DOC["FY25"], "1H26": DOC["1H26"]}
# 百萬人民幣（公告千元 ÷ 1,000）。1H25＝2026 中期公告重列比較數；2H25＝FY2025 − 1H25（Derived）。
_FY25 = {"rev": 3858.738, "img": 2954.033, "ad": 842.595, "oth": 62.110, "cogs": 1019.925, "sm": 599.571, "ga": 451.401, "rd": 945.370,
         "oinc": 20.074, "ogain": 532.872, "cbx": -511.811, "imp": -11.731 - 23.656, "fin": 55.274, "eqm": 1.380, "tax": 207.861, "ni": 697.012, "sbc": 118.496}
_H125 = {"rev": 1812.888, "img": 1351.353, "ad": 433.549, "oth": 27.986, "cogs": 447.884, "sm": 290.667, "ga": 216.617, "rd": 451.347,
         "oinc": 14.537, "ogain": 28.131, "cbx": 0.0, "fin": 37.359, "eqm": -4.270, "tax": 37.705, "ni": 441.992, "sbc": 57.421}
_H126 = {"rev": 2212.839, "img": 1769.111, "ad": 414.656, "oth": 29.072, "cogs": 631.348, "sm": 327.618, "ga": 222.784, "rd": 473.138,
         "oinc": 5.691, "ogain": 201.199, "cbx": 0.0, "fin": -19.577, "eqm": 2.296, "tax": 128.093, "ni": 617.459, "sbc": 65.566}
# 減值與其他（公告未在半年度單列者）：除稅前利潤減其餘各項（Derived 殘差）
_PBT = {"1H25": 479.697, "1H26": 745.552}
for _h, _d in (("1H25", _H125), ("1H26", _H126)):
    _d["imp"] = _PBT[_h] - (_d["rev"] - _d["cogs"] - _d["sm"] - _d["ga"] - _d["rd"] + _d["oinc"] + _d["ogain"] + _d["cbx"] + _d["fin"] + _d["eqm"])
HKEYS = ["rev", "img", "ad", "oth", "cogs", "sm", "ga", "rd", "oinc", "ogain", "cbx", "imp", "fin", "eqm", "tax", "ni", "sbc"]
HDATA = {k: [round(_H125[k], 3), round(_FY25[k] - _H125[k], 3), round(_H126[k], 3)] for k in HKEYS}
HLAB = {"rev": "合併營收（持續經營）", "img": "影像與設計產品收入", "ad": "廣告收入", "oth": "其他收入（含美業解決方案的 AI 測膚等）", "cogs": "銷售成本（含算力、頻寬、儲存與第三方 API 成本）",
        "sm": "銷售及營銷開支", "ga": "行政開支", "rd": "研發開支", "oinc": "其他收入（營業外補助等，公告『其他收入』）", "ogain": "其他收益（虧損）淨額（投資公允價值變動等）",
        "cbx": "可換股債券以股份為基礎的非現金開支（阿里巴巴可換股債券）", "imp": "減值與其他（金融資產減值、商譽減值等；半年值為殘差）", "fin": "財務收益（成本）淨額",
        "eqm": "權益法入賬投資損益", "tax": "所得稅開支", "ni": "持續經營業務期內利潤", "sbc": "以股份為基礎的薪酬（經調整淨利調節項）"}
HBASIS = {"imp": "1H25、1H26＝除稅前利潤 − 其餘各項（Derived 殘差）；FY2025＝金融資產減值 −11.731 ＋ 商譽減值 −23.656",
          "rev": "持續經營業務口徑（2025 年終止美妝供應鏈業務，1H25 為重列比較數）", "tax": "所得稅開支為正"}
# 期末營運指標（百萬；用戶與付費率）：FY2024、1H25、FY2025、1H26
OPS_P = ["FY2024", "1H25", "FY2025", "1H26"]
OPS = {
    "subs_l": ("付費訂閱用戶：生活場景應用（期末）", [11.32, 13.54, 14.75, 16.09]),
    "subs_p": ("付費訂閱用戶：生產力應用（期末）", [1.29, 1.81, 2.16, 2.35]),
    "mau_l": ("月活躍用戶：生活場景應用（期末月）", [244, 257, 252, 249]),
    "mau_p": ("月活躍用戶：生產力應用（期末月）", [22, 23, 24, 33]),
    "mau_os": ("月活躍用戶：中國內地以外", [95, 98, 101, 101]),
}
OPS_SRC = {"FY2024": DOC["FY25"], "1H25": DOC["1H26"], "FY2025": DOC["FY25"], "1H26": DOC["1H26"]}
# 年度（FY2024 重列、FY2025；2025 年度業績公告）
YYR = ["FY2024", "FY2025"]
YDATA = {
    "y_rev": ("合併營收（持續經營）", [2996.182, 3858.738]),
    "y_img": ("影像與設計產品收入", [2085.616, 2954.033]),
    "y_ad": ("廣告收入", [853.467, 842.595]),
    "y_oth": ("其他收入", [57.099, 62.110]),
    "y_cogs": ("銷售成本", [718.370, 1019.925]),
    "y_sm": ("銷售及營銷開支", [477.856, 599.571]),
    "y_ga": ("行政開支", [396.014, 451.401]),
    "y_rd": ("研發開支", [910.703, 945.370]),
    "y_oinc": ("其他收入（營業外）", [23.618, 20.074]),
    "y_ogain": ("其他收益（虧損）淨額", [-364.768, 532.872]),
    "y_cbx": ("可換股債券以股份為基礎的非現金開支", [0.0, -511.811]),
    "y_imp": ("減值、加密貨幣減值撥回與處置收益、商譽減值", [-2.751 + 639.556, -11.731 - 23.656]),
    "y_fin": ("財務收益淨額", [50.654, 55.274]),
    "y_eqm": ("權益法入賬投資損益", [-23.668, 1.380]),
    "y_pbt": ("除稅前利潤", [815.880, 904.873]),
    "y_tax": ("所得稅開支", [17.233, 207.861]),
    "y_ni": ("持續經營業務年內利潤", [798.647, 697.012]),
    "y_np": ("年內利潤（含終止經營）", [806.160, 547.357]),
    "y_adjni": ("經調整淨利潤（公司定義，非 IFRS；全體，含非控制性權益）", [588.521, 937.904]),
    "y_adjni_att": ("經調整淨利潤（公司定義，非 IFRS；本公司權益持有人應佔）", [586.167, 965.347]),
    "y_sbc": ("以股份為基礎的薪酬", [84.290, 118.496]),
    "y_da": ("折舊（物業、廠房及設備與使用權資產）＋無形資產攤銷", [70.423 + 9.364, 67.342 + 12.078]),
    "y_capex": ("資本開支", [52.973, 49.867]),
    "y_comp": ("算力、頻寬、儲存與 API 成本（銷售成本內）", [336.6, 414.9]),
}

YBASIS = {
    "y_adjni": "公司非 IFRS 口徑：含終止經營業務（美妝供應鏈）業績、全體（歸母＋非控制性權益）；調節項含以股份為基礎的薪酬、金融資產公允價值變動、可換股債券非現金開支 511.8（FY2025）、加密貨幣減值撥回與處置收益（FY2024 −639.6）、減值與稅務影響。"
               "與歸母經調整淨利差在非控制性權益：FY2025 937.9＝歸母 965.3 − 非控制性權益 27.4；FY2024 588.5＝歸母 586.2＋非控制性權益 2.4。只作對照、不承重",
    "y_adjni_att": "同上口徑，本公司權益持有人應佔（股息約為此數 40%）；只作對照、不承重",
}
_PS = PSP
SINGLE_BASE = {
  # key: (指標, 數值, 單位, 期間, 口徑, 出處, 標記, 誘因)
  "px": ("股價（收盤，港元）", PXC["close"], "港元", PXC["date"], "收盤（Yahoo Finance 日線，未還原股利）", PXC["source"], "Verified", ""),
  "fxh": ("港元兌人民幣（1 人民幣折合港元）", FXH, "港元/人民幣", PXUSDHKD["date"], f"美元兌港元 {PXUSDHKD['rate']:.5f} ÷ 美元兌人民幣 {PXUSDCNY['rate']:.4f}（兩者同日 Yahoo Finance 收盤交叉）", f"software_ai/data/px/closes_{PX.DATE}.csv（FX_USDHKD、FX_USDCNY）", "Derived", ""),
  "sh_iss": ("已發行股份（含庫存股，2026-06-30）", 4586.17928, "百萬股", "2026-06-30", "4,586,179,280 股，其中庫存股 63,002,500 股", DOC["1H26"], "Verified", ""),
  "sh_tre": ("庫存股（2026-06-30）", 63.0025, "百萬股", "2026-06-30", "回購後以庫存股持有、未註銷", DOC["1H26"], "Verified", ""),
  "sh_oct": ("流通股（不含庫存股，2026-10-31）", 4508.588728, "百萬股", "2026-10-31", "庫存股 78,942,500；9 月回購 7.7 百萬股、10 月 8.24 百萬股；9 月期權行使發行 1.35 百萬股（月報表轉載）", DOC["MR10"], "Verified", ""),
  "wb_h126": ("加權平均股數 1H26（基本／攤薄，千股）", 4539.285, "百萬股", "1H26", "基本 4,539,285、攤薄 4,561,474（攤薄調整 0.49%）", DOC["1H26"], "Verified", ""),
  "wb_fy25": ("加權平均股數 FY2025（基本／攤薄，千股）", 4538.255, "百萬股", "FY2025", "基本 4,538,255、攤薄 4,574,186（攤薄調整 0.79%）", DOC["FY25"], "Verified", ""),
  "cash": ("現金及現金等價物", 1359.983, "百萬人民幣", "2026-06-30", "簡明合併資產負債表", DOC["1H26"], "Verified", ""),
  "tdep": ("定期存款（流動 2,287.321＋非流動 695.006）", 2982.327, "百萬人民幣", "2026-06-30", "同上", DOC["1H26"], "Verified", ""),
  "wmp_st": ("以公允價值計量且其變動計入損益的金融資產（流動，短期理財）", 115.846, "百萬人民幣", "2026-06-30", "同上", DOC["1H26"], "Verified", ""),
  "oth_st": ("其他短期投資", 257.401, "百萬人民幣", "2026-06-30", "同上", DOC["1H26"], "Verified", ""),
  "wmp_lt": ("長期理財（按攤餘成本）", 34.572, "百萬人民幣", "2026-06-30", "同上", DOC["1H26"], "Verified", ""),
  "wmp_st2": ("理財投資（按攤餘成本，流動；短期投資內）", 68.753, "百萬人民幣", "2026-06-30", "短期投資合計 442.000＝理財（公允價值）115.846＋理財（攤餘成本）68.753＋其他投資 257.401", DOC["1H26"], "Verified", ""),
  "fvoci": ("以公允價值計量且其變動計入其他綜合收益的金融資產", 15.875, "百萬人民幣", "2026-06-30", "簡明合併資產負債表", DOC["1H26"], "Verified", ""),
  "eq_inv": ("於聯營公司及合營企業的投資", 1142.215, "百萬人民幣", "2026-06-30", "簡明合併資產負債表；含深圳護家科技（HBN）約 23.81%", DOC["1H26"], "Verified", ""),
  "cb_sh": ("可換股債券全部轉換的換股數（2026-06-30）", 327.370375, "百萬股", "2026-06-30", "中期公告附註：倘於 2026-06-30 悉數轉換，將發行 327,370,375 股", DOC["1H26"], "Verified", ""),
  "fv_nc": ("以公允價值計量且其變動計入損益的金融資產（非流動；策略投資）", 1072.301, "百萬人民幣", "2026-06-30", "同上；非上市股權為主", DOC["1H26"], "Verified", ""),
  "bor": ("借款", 60.0, "百萬人民幣", "2026-06-30", "同上", DOC["1H26"], "Verified", ""),
  "cb": ("可換股債券（阿里巴巴認購，帳面）", 1422.169, "百萬人民幣", "2026-06-30", "同上；本金 2.5 億美元、票息 1%、2028-12-31 到期；換股價 6.00 港元（遠高於現價），視為債務", DOC["1H26"], "Verified", ""),
  "cb_px": ("可換股債券換股價", 6.00, "港元", "2025-05-20", "初始換股價；發行公告上限 335,513,916 股（本金加至到期全部利息，按 6.00 港元與 1 美元兌 7.8178 港元全數轉換）；評價日換股數用中期公告 327,370,375 股；到期按面值加應計利息贖回", DOC["CB"], "Verified", ""),
  "lease": ("租賃負債（非流動 21.129＋流動 19.598）", 40.727, "百萬人民幣", "2026-06-30", "同上；IFRS 16", DOC["1H26"], "Verified", ""),
  "nci": ("非控制性權益（負值＝虧損）", -37.044, "百萬人民幣", "2026-06-30", "同上", DOC["1H26"], "Verified", ""),
  "equity": ("權益總額", 5820.851, "百萬人民幣", "2026-06-30", "同上", DOC["1H26"], "Verified", ""),
  "capex_h126": ("資本開支 1H26（物業及設備 15.736＋無形資產 0.528）", 16.264, "百萬人民幣", "1H26", "1H25 為 31.039（含土地使用權 22.660）", DOC["1H26"], "Verified", ""),
  "dps_f25": ("FY2025 末期股息（每股，港元，股份溢價派付）", 0.05, "港元", "FY2025", "中期 0.045＋末期 0.05＝0.095；約為經調整歸母淨利 40%", DOC["FY25"], "Verified", ""),
  "dps_i26": ("FY2026 中期股息（每股，港元）", 0.067, "港元", "1H26", "合計約 3.03 億港元", DOC["1H26"], "Verified", ""),
  "dps_sp25": ("2025-02 特別股息（每股，港元）", 0.109, "港元", "2025-02-27", "合計 457.615 百萬人民幣；一次性，不外推", DOC["FY25"], "Verified", ""),
  "pen_l26": ("付費率：生活場景應用（1H26）", 0.065, "比例", "1H26", "1H25 5.3%、FY2025 5.9%、FY2024 4.6%", DOC["1H26"], "Verified", ""),
  "pen_p26": ("付費率：生產力應用（1H26）", 0.071, "比例", "1H26", "1H25 7.9%、FY2025 9.0%、FY2024 5.9%；1H26 生產力 MAU 由 24 升至 33 百萬，新用戶尚未轉付費", DOC["1H26"], "Verified", ""),
  "arppu_ratio": ("生產力應用 ARPPU 相對生活場景應用", 1.5, "倍", "1H26", "公司稱生產力應用 ARPPU 約高 50%；MVLAND 月均 ARPPU 約 220 元", DOC["EM"], "Interested-party", "管理層自揭 KPI 經媒體轉述"),
  "ai_arr": ("AI 生產力應用年度經常性收入（ARR）", 620, "百萬人民幣", "2026-06", "開拍與 Vmake Labs ARR 分別逾上年 2 倍與 3 倍", DOC["1H26"], "Interested-party", "管理層自揭 KPI（ARR 非 IFRS）"),
  "ai_pen": ("付費用戶中使用 AI 功能的比例（2Q26）", 0.46, "比例", "2Q26", "公司稱逾 46%", DOC["EM"], "Interested-party", "管理層自揭 KPI 經媒體轉述"),
  "ai_pts": ("AI 算力點消耗增長（1H26 累計）", 1.13, "比例", "1H26", "1Q26、2Q26 各季增逾 46%", DOC["1H26"], "Interested-party", "管理層自揭 KPI"),
  "own_model": ("自研模型生成占比", 0.96, "比例", "1H26", "逾 96% 輸出由自研模型生成；第三方 API 成本約為影像與設計收入的中個位數百分比", DOC["1H26"], "Interested-party", "管理層自揭"),
  "q3_g": ("影像與設計產品收入年增（3Q26）", 0.282, "比例", "3Q26", "收入約 10 億人民幣；投資者日披露", "https://technode.com/2026/10/26/meitus-paying-subscribers-approach-20-million-as-ai-productivity-revenue-expands/ ；https://stock.10jqka.com.cn/20261027/c681141535.shtml", "Interested-party", "管理層自揭 KPI 經媒體轉述"),
  "q3_subs": ("付費訂閱用戶合計", 19.83, "百萬", "2026-09-30", "單季增加 1.39 百萬", "https://technode.com/2026/10/26/meitus-paying-subscribers-approach-20-million-as-ai-productivity-revenue-expands/ ；https://stock.10jqka.com.cn/20261027/c681141535.shtml", "Interested-party", "管理層自揭 KPI 經媒體轉述"),
  "q3_subp": ("付費訂閱用戶：生產力應用", 2.39, "百萬", "2026-09-30", "年增 18.3%", "https://technode.com/2026/10/26/meitus-paying-subscribers-approach-20-million-as-ai-productivity-revenue-expands/ ；https://stock.10jqka.com.cn/20261027/c681141535.shtml", "Interested-party", "管理層自揭 KPI 經媒體轉述"),
  "vip_share": ("VIP 訂閱收入占總收入", 0.799, "比例", "1H26", "1H25 74.5%", DOC["EM"], "Interested-party", "媒體轉述公司資料"),
  "comp25": ("算力、頻寬、儲存與 API 成本 FY2025", 414.9, "百萬人民幣", "FY2025", "FY2024 336.6；其中雲端算力 231.6（年增 16.4%，近半用於推論）；第三方 API 成本約為銷售成本的中個位數百分比", DOC["FY25"], "Verified", ""),
  "gm": ("毛利率", 0.715, "比例", "1H26", "1H25 75.3%；FY2025 73.6%（FY2024 76.0%）；公司稱廣告占比下降與算力、API 成本上升", DOC["1H26"], "Verified", ""),
  "beta_sa": ("β（StockAnalysis，5 年）", 1.39, "倍", "2026-11-26", "頁面快取日 2026-11-26", DOC["SA_STAT"], "Verified", ""),
  "beta_yf": ("β（Yahoo Finance，5 年月）", 1.39, "倍", "2026-10-27", "與 StockAnalysis 相同（同一類資料商口徑，有效獨立路徑 1）", DOC["YF"], "Verified", ""),
  "beta_ks": ("快手 β（StockAnalysis；快手模型 In 頁沿用值）", 1.27, "倍", "2026-10-15", "software_ai/kuaishou/data/inputs/in.csv 的 beta 列", "https://stockanalysis.com/quote/hkg/1024/statistics/", "Verified", ""),
  "beta_tc": ("騰訊 β（StockAnalysis；騰訊模型 In 頁沿用值）", 0.75, "倍", "2026-11-14", "software_ai/tencent/data/inputs/in.csv 的 beta 列", "https://stockanalysis.com/quote/hkg/0700/statistics/", "Verified", ""),
  "rf_hk": ("無風險利率（香港 10 年期政府債）", 0.0394, "比例", "2026-12-18", "Trading Economics 頁面：rose to 3.94% on December 18, 2026；共用利率檔 HK 為 2026-12-02 的 4.00%（逾期），本模型改用 12-18 讀數、只寫進本模型 in.csv", DOC["TE_HK"], "Interested-party", "非官方收盤；單一來源"),
  "rf_cn": ("無風險利率（中國 10 年期，對照）", PXRF_CN["value"], "比例", PXRF_CN["date"], "共用利率檔；只作敏感度對照", f"software_ai/data/market_params_{PX.DATE}.json（{PXRF_CN['source']}）", PXRF_CN["tag"], PXRF_CN.get("note") or "非官方收盤"),
  "cons_tp": ("共識平均目標價（13 位分析師）", 7.72, "港元", "2026-10-02", "StockAnalysis 預測頁，分析師資料更新 2026-10-02；中位 7.01、低 4.50、高 13.34", DOC["SA_FC"], "Interested-party", "賣方預估"),
  "cons_rev26": ("共識營收 FY2026E", 4780, "百萬人民幣", "FY2026", "StockAnalysis 預測頁（2026-10-02 資料）；區間 4.7–5.0 十億", DOC["SA_FC"], "Interested-party", "賣方預估"),
  "cons_rev27": ("共識營收 FY2027E", 5850, "百萬人民幣", "FY2027", "同上（摘要卡）", DOC["SA_FC"], "Interested-party", "賣方預估"),
  **{f"ps_{k.lower()}": (f"同業 P/S（TTM 營收口徑）：{k}", v["ps"], "倍", v["d"], f"{PSP['as_of']} 現價口徑；Comparable 主腿", _PS["source"], "Derived", "") for k, v in _PS.get("peers", {}).items()},
}
SINGLE = SINGLE_BASE
NOTFOUND = ["2026-11 月底流通股數（只取得 2026-10 月報表轉載；11 月起回購未計）",
            "美圖自身對恒生指數迴歸的 β（StockAnalysis 與 Yahoo Finance 同為 1.39，視為同一路徑）",
            "影像與設計產品收入中訂閱與非訂閱（單次購買、企業版）的拆分；本模型 ARPPU 以全部影像與設計收入計",
            "生活場景與生產力應用各自的收入（只有 ARPPU 相對倍數與 AI 生產力應用 ARR）",
            "海外收入金額與占比（只有用戶與付費用戶增速）",
            "1H26 折舊攤銷（中期公告未單列）",
            "3Q26 完整損益（公司不出季報；只有投資者日披露的影像與設計年增與付費用戶，未讀到原始簡報）",
            "財報後（2026-10 之後）賣方共識更新",
            "免費大模型工具（豆包、通義、即夢）對美圖付費轉換或流失的量化證據"]


def facts_rows():
    rows = []

    def add(metric, val, unit, period, basis, src, tag, inc="", ret=None):
        rows.append([metric, val, unit, period, basis, src, ret or RET, tag, inc])
    for k, vals in HDATA.items():
        for h, v in zip(HS, vals):
            tag = "Derived" if (h == "2H25" or k == "imp") else "Verified"
            add(HLAB[k], v, "百萬人民幣", h, HBASIS.get(k, "IFRS 合併；持續經營業務") + ("；2H25＝FY2025 − 1H25" if h == "2H25" else ""),
                "美圖公司業績公告 " + h + "（" + SRC_H[h] + "）", tag)
    for k, (lab, vals) in OPS.items():
        for p, v in zip(OPS_P, vals):
            add(lab, v, "百萬", p, "公司營運數據", "美圖公司業績公告（" + OPS_SRC[p] + "）", "Verified")
    for k, (lab, vals) in YDATA.items():
        for y, v in zip(YYR, vals):
            add(lab, round(v, 3), "百萬人民幣", y, YBASIS.get(k, "IFRS 合併；FY2024 為重列（持續經營）"), "美圖公司 2025 年度業績公告（" + DOC["FY25"] + "）", "Verified")
    MKT = {"px", "fxh", "rf_hk", "rf_cn"} | {k for k in SINGLE if k.startswith("ps_")}
    for k, (m, v, u, p, b, s, t, i) in SINGLE.items():
        add(m, v, u, p, b, s, t, i, RET_MKT if k in MKT else None)
    for nf in NOTFOUND:
        add(nf, "未找到", "—", "—", "不估計；模型以 Assumed 輸入並標明，或不入模型", "—", "Assumed", "")
    return rows


if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_meitu.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    rows = facts_rows()
    with open(out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(rows)
    print("facts_meitu.csv", len(rows), "列")
